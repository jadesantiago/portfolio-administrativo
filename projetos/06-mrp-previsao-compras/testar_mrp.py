#!/usr/bin/env python3
"""
Testes da previsão de compras (MRP).

1. Explosão: o total de cada material confere com uma consulta SQL independente
   (pedido x estrutura da fábrica x estrutura do equipamento).
2. Datas: material de equipamento avulso é preciso em entrega - fabricação; de fábrica completa,
   em entrega - montagem - fabricação. Só sai da conta o que é de pedido em produção com data já passada.
3. Plano: com as compras planejadas o estoque projetado nunca fica abaixo do mínimo,
   as quantidades respeitam o lote e a data de pedir é a data de precisar menos o prazo.
4. Caso fabricado: um material, contas feitas à mão.
5. A solicitação gerada é lida sem erro pelo mapa de cotações (projeto 5).

Uso: python testar_mrp.py
"""
import datetime as dt
import importlib.util
import sqlite3
import sys
import tempfile
from collections import defaultdict
from pathlib import Path

import mrp

ok = True


def checar(cond, msg):
    global ok
    print(("  OK    " if cond else "  FALHA ") + msg)
    ok &= bool(cond)


perto = lambda a, b, tol=1e-6: abs(a - b) <= tol
r = mrp.executar()
HOJE, D = r["hoje"], r["D"]
con = sqlite3.connect(mrp.BASE / "metalurgica_modelo.sqlite")

print("1. Explosão da estrutura")
sql = f"""
with carteira as (
  select v.numero_pedido, i.produto_codigo, i.quantidade
  from pedidos_venda v join itens_pedido_venda i on i.numero_pedido = v.numero_pedido
  where v.status in ({','.join('?' * len(mrp.CARTEIRA))})),
equip as (   -- equipamentos vendidos sozinhos + equipamentos dentro das fábricas
  select c.produto_codigo eq, c.quantidade q from carteira c
  join produtos p on p.codigo = c.produto_codigo where p.tipo <> 'Fábrica completa'
  union all
  select l.componente_codigo, c.quantidade * l.quantidade from carteira c
  join produtos p on p.codigo = c.produto_codigo join lista_materiais l on l.produto_codigo = c.produto_codigo
  where p.tipo = 'Fábrica completa')
select l.componente_codigo, sum(e.q * l.quantidade) from equip e
join lista_materiais l on l.produto_codigo = e.eq and l.componente_tipo = 'Material'
group by 1"""
esperado = dict(con.execute(sql, mrp.CARTEIRA).fetchall())
calculado = defaultdict(float)
for n in r["necessidades"] + r["consumidos"]:
    calculado[n["material"]] += n["quantidade"]
checar(set(esperado) == set(calculado), f"os mesmos {len(esperado)} materiais aparecem nas duas contas")
dif = [m for m in esperado if not perto(esperado[m], calculado[m], 1e-6)]
checar(not dif, "o total de cada material bate com o SQL" + (f" (diferem: {dif})" if dif else ""))
n_eq = con.execute(f"""select sum(case when p.tipo = 'Fábrica completa'
                         then c.quantidade * (select sum(l.quantidade) from lista_materiais l where l.produto_codigo = c.produto_codigo)
                         else c.quantidade end)
                       from pedidos_venda v join itens_pedido_venda c on c.numero_pedido = v.numero_pedido
                       join produtos p on p.codigo = c.produto_codigo
                       where v.status in ({','.join('?' * len(mrp.CARTEIRA))})""", mrp.CARTEIRA).fetchone()[0]
checar(r["k"]["equipamentos"] == round(n_eq), f"{r['k']['equipamentos']} equipamentos a fabricar, como no SQL")

print("2. Datas de necessidade")
prods = D["produtos"]
erros = 0
for e in r["equipamentos"]:
    fab = prods[e["vendido"]]["tipo"] == "Fábrica completa"
    pronto = e["entrega"] - dt.timedelta(days=mrp.MONTAGEM_DIAS if fab else 0)
    inicio = pronto - dt.timedelta(days=prods[e["equipamento"]]["prazo_fabricacao_dias"])
    erros += e["inicio"] != inicio or e["pronto"] != pronto
checar(erros == 0, "início da fabricação = entrega - montagem (só fábrica) - prazo do equipamento")
checar(all(n["iniciado"] and n["data"] < HOJE for n in r["consumidos"]),
       f"as {len(r['consumidos'])} necessidades tiradas da conta são de pedidos em produção com data passada")
checar(not any(n["iniciado"] and n["data"] < HOJE for n in r["necessidades"]),
       "nenhuma necessidade já consumida ficou na conta")
vencidas = [n for n in r["necessidades"] if n["data"] < HOJE]
checar(all(not n["iniciado"] for n in vencidas),
       f"as {len(vencidas)} necessidades com data vencida que ficam na conta são de pedidos que ainda não começaram")

print("3. Plano de compras")
furos = [(c, i) for c, g in r["registros"].items() for i, v in enumerate(g["projetado"]) if v < g["minimo"] - 1e-6]
checar(not furos, "com as compras planejadas o estoque projetado nunca fica abaixo do mínimo"
       + (f" ({furos[:3]})" if furos else ""))
fora_lote = [p for p in r["plano"] if not perto(p["quantidade"] / mrp.LOTE.get(p["unidade"], 1),
                                                 round(p["quantidade"] / mrp.LOTE.get(p["unidade"], 1)))]
checar(not fora_lote, "todas as quantidades são múltiplas do lote de compra")
checar(all(p["pedir"] == p["precisa"] - dt.timedelta(days=p["prazo"]) for p in r["plano"]),
       "data de pedir = data de precisar - prazo do fornecedor")
checar(all(p["prazo"] == D["prazo_real"].get(p["fornecedor"], 10) + mrp.FOLGA_DIAS for p in r["plano"]),
       "o prazo é o prazo real medido no histórico + folga")
sit_ok = all((p["situacao"] == "Pedir hoje (atrasado)") == (p["pedir"] < HOJE) for p in r["plano"])
checar(sit_ok, "a situação 'atrasado' marca exatamente as compras com data de pedir já passada")
for cod, g in r["registros"].items():
    est = g["inicial"]
    for i in range(len(g["bruto"])):
        est += g["receber"][i] + g["planejado"][i] - g["bruto"][i]
        if not perto(est, g["projetado"][i], 1e-3):
            checar(False, f"{cod}: estoque projetado não fecha na semana {i}")
            break
checar(True, "estoque projetado = inicial + a receber + planejado - necessidade, semana a semana")
checar(perto(r["k"]["valor"], sum(p["valor"] for p in r["plano"]), 0.01), "o total do painel é a soma das compras")

print("4. Caso fabricado")
seg = mrp.segunda(HOJE)
Dt = {"materiais": {"X": {"descricao": "Teste", "unidade": "kg", "categoria": "Aço", "estoque_atual": 100,
                          "estoque_minimo": 20, "custo_medio": 10.0}},
      "receber": [], "preferido": {"X": "F"}, "prazo_real": {"F": 5}, "fornecedores": {"F": {"razao_social": "Forn"}}}
nec = [{"material": "X", "quantidade": q, "data": seg + dt.timedelta(days=7 * s), "pedido": f"P{s}"}
       for s, q in ((1, 50), (2, 50), (3, 30), (8, 40))]
_, reg, plano = mrp.planejar(Dt, nec, HOJE)
# semana 2: 100 - 50 - 50 = 0 < 20 -> cobre semanas 2..5: pior saldo 0 - 30 = -30 -> precisa 50 -> lote 50
# semana 8: 50 - 30 = 20 - 40 = -20 < 20 -> precisa 40 -> lote 50
checar([p["quantidade"] for p in plano] == [50, 50], "duas compras de 50 kg (lote de 50)")
checar(plano[0]["precisa"] == seg + dt.timedelta(days=14) and plano[0]["pedir"] == seg + dt.timedelta(days=14 - 7),
       "a primeira é para a semana 2, pedida 7 dias antes (5 de prazo + 2 de folga)")
checar(reg["X"]["projetado"][:4] == [100, 50, 50, 20], "estoque projetado 100 / 50 / 50 / 20 nas primeiras semanas")
checar(plano[0]["pedidos"] == ["P2", "P3"], "a compra mostra os pedidos que ela cobre")

print("5. Solicitação para o mapa de cotações")
spec = importlib.util.spec_from_file_location("mapa_cotacoes", mrp.AQUI.parent / "05-mapa-cotacoes" / "mapa_cotacoes.py")
mc = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mc)
with tempfile.TemporaryDirectory() as tmp:
    arq = Path(tmp) / "sol.xlsx"
    n = mrp.gerar_solicitacao(arq, r)
    sol = mc.ler_propostas(arq)
janela = HOJE + dt.timedelta(days=30)
esperado = defaultdict(float)
for p in r["plano"]:
    if p["pedir"] <= janela:
        esperado[p["material"]] += p["quantidade"]
checar(len(sol["itens"]) == n == len(esperado), f"o mapa de cotações lê os {n} materiais a pedir em 30 dias")
checar(all(perto(i["quantidade"], esperado[i["codigo"]]) for i in sol["itens"]), "quantidades conferem")

con.close()
print("\nTUDO OK" if ok else "\nHÁ FALHAS")
sys.exit(0 if ok else 1)
