#!/usr/bin/env python3
"""
Previsão de compras pela estrutura do produto (MRP simples).

1. Lê a carteira de pedidos de venda (em produção ou aguardando crédito).
2. Explode a estrutura de cada produto em três níveis:
       fábrica completa -> equipamentos -> materiais
   e marca a data em que cada material precisa estar no almoxarifado:
       equipamento vendido sozinho: entrega - prazo de fabricação
       equipamento de uma fábrica:  entrega - montagem (15 dias) - prazo de fabricação do equipamento
   Pedido "em produção" cuja fabricação já começou já tirou o material do estoque e não entra de novo.
3. Semana a semana, para cada material:
       estoque projetado = estoque atual + compras a receber - necessidades
   Quando o estoque projetado fura o estoque mínimo, gera uma compra planejada que cobre
   as próximas 4 semanas, arredondada ao lote, com data de pedir = data de precisar - prazo real do fornecedor (medido no histórico).
4. Gera o plano de compras, a solicitação no formato do mapa de cotações (projeto 5) e o painel
   com o desenho 3D dos equipamentos.

Saídas em ./saida:
    plano_compras_<data>.xlsx     Plano, Registro MRP semana a semana, Necessidades por pedido
    solicitacao_cotacao.xlsx      os itens a comprar, prontos para o mapa de cotações
    painel.html                   dashboard com o 3D dos equipamentos

Uso:
    python mrp.py
    python mrp.py --hoje 2027-01-04
"""
import argparse
import datetime as dt
import json
import math
import sqlite3
import statistics
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parents[1] / "base-de-dados" / "dados"
LOGO = AQUI.parents[1] / "base-de-dados" / "logo_metalurgica_modelo.svg"
HOJE_PADRAO = "2026-12-02"
MONTAGEM_DIAS = 15            # equipamentos de uma fábrica ficam prontos 15 dias antes da entrega
FOLGA_DIAS = 2                # folga sobre o prazo real do fornecedor
COBERTURA_SEMANAS = 4         # cada compra cobre as necessidades das próximas 4 semanas (uma compra por mês)
CARTEIRA = ("Em produção", "Aguardando aprovação de crédito")
LOTE = {"kg": 50, "L": 18, "m": 5, "m²": 1, "m³": 5, "un": 1}   # lote de compra por unidade


def data(s):
    return dt.date.fromisoformat(s[:10]) if s else None


def segunda(d):
    return d - dt.timedelta(days=d.weekday())


def brl(v):
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def lote(q, unidade):
    passo = LOTE.get(unidade, 1)
    return math.ceil(q / passo - 1e-9) * passo


# --------------------------------------------------------------------------- #
# dados
# --------------------------------------------------------------------------- #
def carregar(con):
    con.row_factory = sqlite3.Row
    q = lambda s, *a: [dict(r) for r in con.execute(s, a)]
    produtos = {r["codigo"]: r for r in q("select * from produtos")}
    estrutura = defaultdict(list)
    for r in q("select * from lista_materiais"):
        estrutura[r["produto_codigo"]].append(r)
    materiais = {r["material_codigo"]: r for r in q("select * from materiais_estoque")}
    pedidos = q(f"""select v.numero_pedido, v.data_entrega_prevista, v.status, v.tipo_pedido, c.razao_social cliente,
                           i.produto_codigo, i.quantidade
                    from pedidos_venda v join itens_pedido_venda i on i.numero_pedido = v.numero_pedido
                    join clientes c on c.cliente_id = v.cliente_id
                    where v.status in ({','.join('?' * len(CARTEIRA))})
                    order by v.data_entrega_prevista, v.numero_pedido, i.item""", *CARTEIRA)
    receber = q("""select i.material_codigo, i.quantidade, p.data_entrega_prevista, p.numero_pedido, p.fornecedor_id
                   from itens_pedido_compra i join pedidos_compra p on p.numero_pedido = i.numero_pedido
                   where p.status = 'Aguardando entrega'""")
    fornecedores = {r["fornecedor_id"]: r for r in q("select * from fornecedores")}
    # fornecedor preferido de cada material: o que mais vendeu para a empresa
    preferido = {}
    for r in q("""select i.material_codigo, p.fornecedor_id, count(*) n, sum(i.valor_total) v
                  from itens_pedido_compra i join pedidos_compra p on p.numero_pedido = i.numero_pedido
                  group by 1, 2 order by 1, n desc, v desc"""):
        preferido.setdefault(r["material_codigo"], r["fornecedor_id"])
    # prazo real: da data do pedido até a entrada da nota, por fornecedor
    prazos = defaultdict(list)
    for r in q("""select p.fornecedor_id, julianday(n.data_entrada) - julianday(p.data_pedido) d
                  from pedidos_compra p join nf_entrada n on n.numero_pedido_compra = p.numero_pedido"""):
        prazos[r["fornecedor_id"]].append(r["d"])
    prazo_real = {f: math.ceil(statistics.mean(v)) for f, v in prazos.items()}
    return {"produtos": produtos, "estrutura": estrutura, "materiais": materiais, "pedidos": pedidos,
            "receber": receber, "fornecedores": fornecedores, "preferido": preferido, "prazo_real": prazo_real}


# --------------------------------------------------------------------------- #
# explosão
# --------------------------------------------------------------------------- #
def explodir(D, hoje):
    """Uma linha por material necessário, com a data e o pedido de origem."""
    prods, est = D["produtos"], D["estrutura"]
    necessidades, consumidos, equipamentos = [], [], []

    def materiais_de(cod, qtd, quando, origem):
        for c in est.get(cod, []):
            q = c["quantidade"] * qtd
            if c["componente_tipo"] == "Material":
                reg = {**origem, "material": c["componente_codigo"], "quantidade": q, "data": quando,
                       "produto": cod}
                (consumidos if origem["iniciado"] and quando < hoje else necessidades).append(reg)

    for p in D["pedidos"]:
        entrega = data(p["data_entrega_prevista"])
        cod, qtd = p["produto_codigo"], p["quantidade"]
        base = {"pedido": p["numero_pedido"], "cliente": p["cliente"], "entrega": entrega,
                "iniciado": p["status"] == "Em produção", "vendido": cod}
        if prods[cod]["tipo"] == "Fábrica completa":
            pronto = entrega - dt.timedelta(days=MONTAGEM_DIAS)
            for c in est[cod]:
                inicio = pronto - dt.timedelta(days=prods[c["componente_codigo"]]["prazo_fabricacao_dias"])
                equipamentos.append({**base, "equipamento": c["componente_codigo"], "quantidade": c["quantidade"] * qtd,
                                     "inicio": inicio, "pronto": pronto})
                materiais_de(c["componente_codigo"], c["quantidade"] * qtd, inicio, base)
        else:
            inicio = entrega - dt.timedelta(days=prods[cod]["prazo_fabricacao_dias"])
            equipamentos.append({**base, "equipamento": cod, "quantidade": qtd, "inicio": inicio, "pronto": entrega})
            materiais_de(cod, qtd, inicio, base)
    return necessidades, consumidos, equipamentos


# --------------------------------------------------------------------------- #
# MRP
# --------------------------------------------------------------------------- #
def planejar(D, necessidades, hoje):
    sem0 = segunda(hoje)
    ultima = max([n["data"] for n in necessidades] + [hoje])
    n_sem = (segunda(ultima) - sem0).days // 7 + 2
    semanas = [sem0 + dt.timedelta(days=7 * i) for i in range(n_sem)]
    idx = lambda d: max(0, min(n_sem - 1, (segunda(d) - sem0).days // 7))

    bruto = defaultdict(lambda: [0.0] * n_sem)
    origem = defaultdict(lambda: defaultdict(list))
    for n in necessidades:
        i = idx(n["data"])
        bruto[n["material"]][i] += n["quantidade"]
        origem[n["material"]][i].append(n)
    receb = defaultdict(lambda: [0.0] * n_sem)
    for r in D["receber"]:
        receb[r["material_codigo"]][idx(data(r["data_entrega_prevista"]))] += r["quantidade"]

    registros, plano = {}, []
    for cod, m in sorted(D["materiais"].items()):
        b, rc = bruto[cod], receb[cod]
        forn = D["preferido"].get(cod)
        prazo = D["prazo_real"].get(forn, 10) + FOLGA_DIAS
        estoque, minimo = m["estoque_atual"], m["estoque_minimo"]
        proj, planej = [], [0.0] * n_sem
        for i in range(n_sem):
            estoque += rc[i] - b[i]
            if estoque < minimo - 1e-9:
                # compra que cobre esta semana e as próximas, até COBERTURA_SEMANAS
                saldo, pior = estoque, estoque
                for j in range(i + 1, min(n_sem, i + COBERTURA_SEMANAS)):
                    saldo += rc[j] - b[j]
                    pior = min(pior, saldo)
                q = lote(minimo - pior, m["unidade"])
                planej[i] = q
                estoque += q
                # a necessidade da semana i é na segunda-feira; se veio de uma data já vencida, é para hoje
                precisa = max(hoje, semanas[i]) if i else hoje
                pedir = precisa - dt.timedelta(days=prazo)
                pedidos_origem = sorted({o["pedido"] for j in range(i, min(n_sem, i + COBERTURA_SEMANAS))
                                         for o in origem[cod][j]})
                plano.append({
                    "material": cod, "descricao": m["descricao"], "unidade": m["unidade"], "categoria": m["categoria"],
                    "quantidade": q, "precisa": precisa, "pedir": pedir, "chega": max(precisa, hoje + dt.timedelta(days=prazo)),
                    "atraso": max(0, (hoje - pedir).days), "fornecedor": forn,
                    "fornecedor_nome": D["fornecedores"][forn]["razao_social"] if forn else "sem histórico",
                    "prazo": prazo, "valor": round(q * m["custo_medio"], 2), "semana": i,
                    "pedidos": pedidos_origem or ["estoque mínimo"],
                    "motivo": f"consumo de {', '.join(pedidos_origem)}" if pedidos_origem else "repor estoque mínimo",
                })
            proj.append(round(estoque, 3))
        if any(b) or any(rc) or any(planej):
            registros[cod] = {"bruto": [round(x, 3) for x in b], "receber": rc, "planejado": planej, "projetado": proj,
                              "minimo": minimo, "inicial": m["estoque_atual"], "prazo": prazo, "fornecedor": forn}
    plano.sort(key=lambda p: (p["pedir"], p["material"]))
    for p in plano:
        p["situacao"] = ("Pedir hoje (atrasado)" if p["atraso"] > 0 else
                         "Pedir esta semana" if p["pedir"] <= hoje + dt.timedelta(days=7) else "Programado")
    return semanas, registros, plano


def executar(hoje=HOJE_PADRAO):
    hoje = dt.date.fromisoformat(hoje)
    con = sqlite3.connect(BASE / "metalurgica_modelo.sqlite")
    D = carregar(con)
    con.close()
    nec, cons, equips = explodir(D, hoje)
    semanas, registros, plano = planejar(D, nec, hoje)
    st = Counter(p["situacao"] for p in plano)
    k = {
        "pedidos": len({p["numero_pedido"] for p in D["pedidos"]}),
        "itens_carteira": len(D["pedidos"]),
        "equipamentos": round(sum(e["quantidade"] for e in equips)),
        "materiais_usados": len({n["material"] for n in nec}),
        "materiais_comprar": len({p["material"] for p in plano}),
        "compras": len(plano), "valor": round(sum(p["valor"] for p in plano), 2),
        "atrasadas": st["Pedir hoje (atrasado)"], "esta_semana": st["Pedir esta semana"],
        "valor_30": round(sum(p["valor"] for p in plano if p["pedir"] <= hoje + dt.timedelta(days=30)), 2),
        "consumidos": len(cons), "semanas": len(semanas),
    }
    return {"hoje": hoje, "D": D, "necessidades": nec, "consumidos": cons, "equipamentos": equips,
            "semanas": semanas, "registros": registros, "plano": plano, "k": k}


# --------------------------------------------------------------------------- #
# saídas
# --------------------------------------------------------------------------- #
VERDE = "1F5130"
COR_SIT = {"Pedir hoje (atrasado)": "F8DFDB", "Pedir esta semana": "FBEFCC", "Programado": "E0F0E5"}


def aba(wb, titulo, colunas, linhas, datas=(), moeda=(), larg=None):
    ws = wb.create_sheet(titulo)
    ws.append(colunas)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=VERDE)
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for l in linhas:
        ws.append(l)
    for j, nome in enumerate(colunas, 1):
        letra = get_column_letter(j)
        for c in ws[letra][1:]:
            if nome in datas:
                c.number_format = "DD/MM/YYYY"
            elif nome in moeda:
                c.number_format = "R$ #,##0.00"
        ws.column_dimensions[letra].width = (larg or {}).get(nome) or min(46, max(10, *(len(str(c.value or "")) + 2 for c in ws[letra])))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def gerar_planilha(destino, r):
    wb = Workbook()
    wb.remove(wb.active)
    k = r["k"]
    ws = wb.create_sheet("Resumo")
    ws["A1"] = "Previsão de compras pela estrutura do produto (MRP)"
    ws["A1"].font = Font(bold=True, size=14, color=VERDE)
    ws["A2"] = f"Referência {r['hoje']:%d/%m/%Y} · Metalúrgica Modelo Ltda. (dados fictícios)"
    for i, (rot, v) in enumerate([
            ("Pedidos de venda em carteira", k["pedidos"]), ("Equipamentos a fabricar", k["equipamentos"]),
            ("Materiais usados pela carteira", k["materiais_usados"]), ("Materiais que precisam de compra", k["materiais_comprar"]),
            ("Compras planejadas", k["compras"]), ("Valor estimado das compras", k["valor"]),
            ("Compras que já deviam ter sido pedidas", k["atrasadas"]), ("Compras a pedir nesta semana", k["esta_semana"]),
            ("Valor a pedir nos próximos 30 dias", k["valor_30"])], 4):
        ws.cell(i, 1, rot).font = Font(bold=True)
        c = ws.cell(i, 2, v)
        if "Valor" in rot:
            c.number_format = "R$ #,##0.00"
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 18

    w = aba(wb, "Plano de compras", ["Situação", "Pedir até", "Precisa em", "Material", "Descrição", "Qtd", "Un",
                                     "Fornecedor sugerido", "Prazo (dias)", "Valor estimado", "Motivo"],
            [[p["situacao"], p["pedir"], p["precisa"], p["material"], p["descricao"], p["quantidade"], p["unidade"],
              p["fornecedor_nome"], p["prazo"], p["valor"], p["motivo"]] for p in r["plano"]],
            datas={"Pedir até", "Precisa em"}, moeda={"Valor estimado"}, larg={"Motivo": 60})
    for i, p in enumerate(r["plano"], 2):
        w.cell(i, 1).fill = PatternFill("solid", fgColor=COR_SIT[p["situacao"]])

    sem = r["semanas"]
    linhas = []
    for cod, g in r["registros"].items():
        m = r["D"]["materiais"][cod]
        for rot, chave in [("Necessidade bruta", "bruto"), ("Compras a receber", "receber"),
                           ("Compra planejada", "planejado"), ("Estoque projetado", "projetado")]:
            linhas.append([cod, m["descricao"], m["unidade"], rot] + [round(x, 2) for x in g[chave]])
    aba(wb, "Registro MRP", ["Material", "Descrição", "Un", "Linha"] + [f"{s:%d/%m}" for s in sem], linhas)

    aba(wb, "Necessidades por pedido", ["Pedido", "Cliente", "Entrega do pedido", "Produto vendido", "Equipamento",
                                        "Material", "Quantidade", "Precisa em"],
        [[n["pedido"], n["cliente"], n["entrega"], n["vendido"], n["produto"], n["material"], round(n["quantidade"], 3),
          n["data"]] for n in sorted(r["necessidades"], key=lambda n: (n["data"], n["pedido"]))],
        datas={"Entrega do pedido", "Precisa em"})
    wb.save(destino)


def gerar_solicitacao(destino, r):
    """Planilha no formato do projeto 5 (mapa de cotações): basta lançar as propostas."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Solicitação"
    ws.append(["numero_solicitacao", f"SC-{r['hoje'].year}-MRP"])
    ws.append(["data_solicitacao", r["hoje"]])
    ws.append(["solicitante", "PCP · MRP automático"])
    ws.append([])
    ws.append(["material_codigo", "descricao", "unidade", "quantidade", "data_necessaria"])
    janela = r["hoje"] + dt.timedelta(days=30)
    junta = defaultdict(lambda: [0.0, None, None, None])
    for p in r["plano"]:
        if p["pedir"] <= janela:
            j = junta[p["material"]]
            j[0] += p["quantidade"]
            j[1], j[2] = p["descricao"], p["unidade"]
            j[3] = min(j[3] or p["precisa"], p["precisa"])
    for cod, (q, d, u, nec) in sorted(junta.items(), key=lambda x: x[1][3]):
        ws.append([cod, d, u, q, nec])
    wb.create_sheet("Propostas").append(["fornecedor_id", "material_codigo", "preco_unitario", "ipi_pct",
                                         "frete_total_proposta", "prazo_entrega_dias", "condicao_pagamento",
                                         "validade_proposta"])
    wb.save(destino)
    return len(junta)


def gerar_painel(destino, r):
    iso = lambda d: d.isoformat() if d else None
    D = r["D"]
    usados = {e["equipamento"] for e in r["equipamentos"]} | {p["produto_codigo"] for p in D["pedidos"]}
    produtos = {c: {"c": c, "d": p["descricao"], "t": p["tipo"], "prazo": p["prazo_fabricacao_dias"], "peso": p["peso_kg"],
                    "cv": p["potencia_motor_cv"], "carteira": c in usados,
                    "bom": [{"c": x["componente_codigo"], "q": x["quantidade"], "u": x["unidade"], "t": x["componente_tipo"]}
                            for x in D["estrutura"].get(c, [])]}
                for c, p in D["produtos"].items()}
    falta = defaultdict(list)
    for p in r["plano"]:
        falta[p["material"]].append({"sit": p["situacao"], "pedir": iso(p["pedir"]), "q": p["quantidade"]})
    dados = {
        "gerado_em": f"{dt.datetime.now():%d/%m/%Y %H:%M}", "hoje": iso(r["hoje"]), "k": r["k"],
        "montagem": MONTAGEM_DIAS,
        "semanas": [iso(s) for s in r["semanas"]],
        "produtos": produtos,
        "materiais": {c: {"d": m["descricao"], "u": m["unidade"], "cat": m["categoria"], "est": m["estoque_atual"],
                          "min": m["estoque_minimo"], "custo": m["custo_medio"]} for c, m in D["materiais"].items()},
        "registros": r["registros"],
        "plano": [{**{k2: v for k2, v in p.items() if k2 not in ("pedir", "precisa", "chega")},
                   "pedir": iso(p["pedir"]), "precisa": iso(p["precisa"]), "chega": iso(p["chega"])} for p in r["plano"]],
        "falta": falta,
        "carteira": [{"pedido": p["numero_pedido"], "cliente": p["cliente"], "entrega": p["data_entrega_prevista"],
                      "status": p["status"], "produto": p["produto_codigo"], "q": p["quantidade"]} for p in D["pedidos"]],
        "equipamentos": [{"pedido": e["pedido"], "eq": e["equipamento"], "q": e["quantidade"], "inicio": iso(e["inicio"]),
                          "pronto": iso(e["pronto"]), "vendido": e["vendido"]} for e in r["equipamentos"]],
        "fornecedores": {f: D["fornecedores"][f]["razao_social"] for f in set(D["preferido"].values())},
    }
    js = json.dumps(dados, ensure_ascii=False).replace("</", "<\\/")
    logo = LOGO.read_text(encoding="utf-8").replace("<svg ", '<svg class="logo" ', 1)
    modelo = (AQUI / "painel_modelo.html").read_text(encoding="utf-8")
    modelos3d = (AQUI / "modelos3d.js").read_text(encoding="utf-8")
    destino.write_text(modelo.replace("/*__DADOS__*/null", js).replace("<!--__LOGO__-->", logo)
                       .replace("/*__MODELOS3D__*/", modelos3d), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description="Previsão de compras pela estrutura do produto (MRP simples).")
    ap.add_argument("--hoje", default=HOJE_PADRAO, help="data de referência AAAA-MM-DD")
    ap.add_argument("--saida", type=Path, default=AQUI / "saida")
    args = ap.parse_args()
    r = executar(args.hoje)
    args.saida.mkdir(parents=True, exist_ok=True)
    planilha = args.saida / f"plano_compras_{r['hoje']:%Y-%m-%d}.xlsx"
    gerar_planilha(planilha, r)
    n_sol = gerar_solicitacao(args.saida / "solicitacao_cotacao.xlsx", r)
    gerar_painel(args.saida / "painel.html", r)
    k = r["k"]
    print(f"Carteira: {k['pedidos']} pedidos, {k['equipamentos']} equipamentos a fabricar, {k['materiais_usados']} materiais")
    print(f"  necessidades já consumidas (fabricação começou)  {k['consumidos']}")
    print(f"  compras planejadas    {k['compras']} de {k['materiais_comprar']} materiais, {brl(k['valor'])}")
    print(f"  pedir hoje (atrasado) {k['atrasadas']}   pedir esta semana {k['esta_semana']}   30 dias {brl(k['valor_30'])}")
    for p in r["plano"][:8]:
        print(f"  {p['pedir']:%d/%m} {p['material']} {p['descricao'][:30]:30} {p['quantidade']:>9,.0f} {p['unidade']:3} "
              f"{p['situacao']:22} {p['motivo'][:50]}")
    print(f"Planilha:    {planilha}")
    print(f"Solicitação: {args.saida / 'solicitacao_cotacao.xlsx'} ({n_sol} materiais para cotar)")
    print(f"Painel:      {args.saida / 'painel.html'}")


if __name__ == "__main__":
    main()
