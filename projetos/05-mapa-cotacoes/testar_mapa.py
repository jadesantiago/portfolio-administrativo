#!/usr/bin/env python3
"""
Testes do mapa comparativo de cotações.

1. Valor presente: as contas batem com a fórmula feita à mão.
2. Mapa do exemplo: totais conferem item a item, e a recomendação é a mais barata
   de todas as combinações que entregam no prazo (conferida por força bruta, aqui no teste).
3. Casos fabricados: proposta vencida fica fora, fornecedor que atrasa só ganha se ninguém
   entrega a tempo, item que ninguém cotou impede a recomendação.
4. Histórico: os números conferem com consultas SQL independentes.

Uso: python testar_mapa.py
"""
import copy
import datetime as dt
import itertools
import sys

import mapa_cotacoes as mc

ok = True


def checar(cond, msg):
    global ok
    print(("  OK    " if cond else "  FALHA ") + msg)
    ok &= bool(cond)


perto = lambda a, b, tol=0.02: abs(a - b) <= tol
HOJE = dt.date.fromisoformat(mc.HOJE_PADRAO)

print("1. Valor presente")
checar(mc.parcelas_dias("30/60/90 dias") == [30, 60, 90] and mc.parcelas_dias("À vista") == [0], "lê as condições de pagamento")
checar(perto(mc.fator_vp("À vista"), 1.0, 1e-9), "à vista vale 100%")
esperado = (1 / 1.016 ** (28 / 30) + 1 / 1.016 ** (56 / 30)) / 2
checar(perto(mc.fator_vp("28/56 dias"), esperado, 1e-9), f"28/56 dias a 1,6% a.m. = {esperado:.4f}")
checar(mc.fator_vp("30/60/90 dias") < mc.fator_vp("28/56 dias") < mc.fator_vp("28 dias") < 1, "pagar mais tarde vale menos hoje")
checar(mc.alcada(9_999) == "Comprador" and mc.alcada(50_000) == "Gerente administrativo" and mc.alcada(50_001) == "Diretoria",
       "alçadas de aprovação")

print("2. Mapa do exemplo")
con = mc.abrir_base()
sol = mc.ler_propostas(mc.EXEMPLO)
m = mc.montar_mapa(sol, con, HOJE)
qtd = {i["codigo"]: i["quantidade"] for i in sol["itens"]}
for f in m["fornecedores"]:
    linhas = [p for p in sol["propostas"] if p["fornecedor_id"] == f["id"]]
    soma = sum(p["preco_unitario"] * qtd[p["material_codigo"]] * (1 + (p["ipi_pct"] or 0) / 100) for p in linhas)
    checar(perto(f["total"], soma + f["frete"]), f"{f['id']}: total {mc.brl(f['total'])} = itens + IPI + frete")

# força bruta independente: cada item para qualquer fornecedor que cotou, frete de quem for usado
melhor = None
ofertas = {c: [f for f in m["fornecedores"] if c in f["linhas"]] for c in qtd}
for combo in itertools.product(*ofertas.values()):
    if any(c in f["atrasa"] for c, f in zip(qtd, combo)):
        continue
    usados = {f["id"]: f for f in combo}
    efetivo = sum(f["linhas"][c]["total"] * f["fator_vp"] for c, f in zip(qtd, combo))
    efetivo += sum(f["frete"] * f["fator_vp"] for f in usados.values())
    if melhor is None or efetivo < melhor[0] - 1e-6:
        melhor = (efetivo, {c: f["id"] for c, f in zip(qtd, combo)})
rec = m["recomendado"]
checar(perto(rec["efetivo"], melhor[0], 0.05), f"recomendação = mínimo da força bruta ({mc.brl(melhor[0])})")
checar(not rec["atrasos"], "recomendação entrega tudo no prazo")
checar(set(rec["escolha"]) == set(qtd), "recomendação cobre todos os itens")
f3 = next(f for f in m["fornecedores"] if f["id"] == "F003")
checar(f3["atrasa"] and "F003" not in rec["fornecedores"], "o menor preço no papel (F003) fica fora porque atrasa")
checar(m["alcada"] == mc.alcada(rec["total"]), f"alçada: {m['alcada']}")

print("3. Casos fabricados")
s2 = copy.deepcopy(sol)
for p in s2["propostas"]:
    if p["fornecedor_id"] == "F002":
        p["validade_proposta"] = HOJE - dt.timedelta(days=1)
m2 = mc.montar_mapa(s2, con, HOJE)
checar(all("F002" not in c["fornecedores"] for c in m2["cenarios"]), "proposta vencida não entra em nenhum cenário")
s3 = copy.deepcopy(sol)
for i in s3["itens"]:
    i["necessario"] = HOJE + dt.timedelta(days=60)
m3 = mc.montar_mapa(s3, con, HOJE)
checar("F003" in m3["recomendado"]["fornecedores"], "sem pressa de prazo, o mais barato (F003) volta a ganhar itens")
s4 = copy.deepcopy(sol)
s4["itens"].append({"codigo": "M999", "descricao": "Item que ninguém cotou", "unidade": "un", "quantidade": 1,
                    "necessario": HOJE + dt.timedelta(days=30)})
m4 = mc.montar_mapa(s4, con, HOJE)
checar(m4["recomendado"] is None and "Nenhuma combinação" in mc.texto_recomendacao(m4), "item sem proposta: sem recomendação, pede nova cotação")

print("4. Histórico x consulta independente")
h = mc.analisar_historico(con, HOJE)
k = h["k"]
sql = lambda s: con.execute(s).fetchone()[0]
checar(k["processos"] == sql("select count(distinct numero_pedido_compra) from cotacoes"), f"{k['processos']} pedidos cotados")
checar(k["pedidos"] == sql("select count(*) from pedidos_compra"), f"{k['pedidos']} pedidos de compra")
checar(k["por_prazo"] == sql("select count(*) from cotacoes where escolhida = 'Sim' and motivo_escolha = 'Menor prazo de entrega'"),
       f"{k['por_prazo']} escolhas pelo prazo")
premio = sql("""select sum(c.valor_total_cotado - (select min(valor_total_cotado) from cotacoes x
                                                where x.numero_pedido_compra = c.numero_pedido_compra))
                from cotacoes c where c.escolhida = 'Sim'""")
checar(perto(k["premio_prazo"], premio), f"pago a mais por prazo = {mc.brl(premio)}")
checar(perto(k["valor_sem_cotacao"], sql("""select sum(valor_total) from itens_pedido_compra where numero_pedido not in
                                            (select numero_pedido_compra from cotacoes)""")), "valor comprado sem cotação")
checar(all(x["preco"] > x["referencia"] * (1 + mc.TOLERANCIA) and x["excesso"] > 0 for x in h["sem_cotacao"]),
       f"{len(h['sem_cotacao'])} alertas, todos acima da tolerância")
entregas = sql("select count(*) from nf_entrada")
checar(sum(s["entregas"] for s in h["fornecedores"]) == entregas, f"{entregas} entregas na pontualidade")

print("\nTODOS OS TESTES PASSARAM" if ok else "\nHÁ TESTES FALHANDO")
sys.exit(0 if ok else 1)
