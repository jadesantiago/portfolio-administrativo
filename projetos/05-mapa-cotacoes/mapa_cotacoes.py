#!/usr/bin/env python3
"""
Mapa comparativo de cotações.

1. Nova cotação: lê a planilha com a solicitação de compra e as propostas dos fornecedores
   e monta o mapa comparativo. Compara o custo de verdade de cada proposta:
       preço + IPI + frete, trazido a valor presente pela condição de pagamento
       (pagar em 30/60/90 dias custa menos que pagar à vista), e confere se o prazo
       de entrega atende a data em que o material é necessário.
   Testa todas as combinações de fornecedores (comprar tudo de um, ou dividir) e
   recomenda a mais barata que entrega a tempo.
2. Histórico: revê as cotações e compras da base:
       - decisões que mudariam se o custo de pagamento entrasse na conta;
       - quanto a empresa pagou a mais para receber mais rápido;
       - compras feitas sem cotação com preço acima do que se pagou pelo mesmo material na época;
       - pontualidade de cada fornecedor.

Saídas em ./saida:
    mapa_<solicitação>.xlsx     o mapa para aprovação, com cenários e alçada
    historico_compras.xlsx      decisões, compras sem cotação e fornecedores
    painel.html                 painel visual com as três partes

Uso:
    python mapa_cotacoes.py                               -> exemplo em entrada/SC-2026-0047.xlsx
    python mapa_cotacoes.py --propostas outra.xlsx
    python mapa_cotacoes.py --modelo                      -> cria a planilha em branco para uma nova cotação
"""
import argparse
import datetime as dt
import itertools
import json
import math
import re
import sqlite3
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parents[1] / "base-de-dados" / "dados"
LOGO = AQUI.parents[1] / "base-de-dados" / "logo_metalurgica_modelo.svg"
EXEMPLO = AQUI / "entrada" / "SC-2026-0047.xlsx"
HOJE_PADRAO = "2026-12-02"
TAXA_MES = 0.016             # custo do dinheiro: taxa do capital de giro da empresa (1,6% a.m.)
TOLERANCIA = 0.03            # compra sem cotação mais de 3% acima da referência vira alerta
JANELA_REF = 45              # dias antes e depois para achar o preço de referência
ALCADAS = [(10_000, "Comprador"), (50_000, "Gerente administrativo"), (math.inf, "Diretoria")]


def data(s):
    if isinstance(s, dt.datetime):
        return s.date()
    if isinstance(s, dt.date):
        return s
    return dt.date.fromisoformat(str(s)[:10]) if s else None


def brl(v):
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def pct(v, casas=1):
    return f"{v:+.{casas}f}%".replace(".", ",")


# --------------------------------------------------------------------------- #
# dinheiro no tempo
# --------------------------------------------------------------------------- #
def parcelas_dias(condicao):
    """'28/56 dias' -> [28, 56]; 'À vista' -> [0]."""
    nums = [int(n) for n in re.findall(r"\d+", condicao or "")]
    return nums or [0]


def fator_vp(condicao, taxa=TAXA_MES):
    """Quanto vale hoje R$ 1 pago nessa condição, em parcelas iguais."""
    ds = parcelas_dias(condicao)
    return sum(1 / (1 + taxa) ** (d / 30) for d in ds) / len(ds)


def alcada(valor):
    return next(nome for limite, nome in ALCADAS if valor <= limite)


# --------------------------------------------------------------------------- #
# referências da base
# --------------------------------------------------------------------------- #
def abrir_base():
    con = sqlite3.connect(BASE / "metalurgica_modelo.sqlite")
    con.row_factory = sqlite3.Row
    return con


def fornecedores(con):
    return {r["fornecedor_id"]: dict(r) for r in con.execute("select * from fornecedores")}


def materiais(con):
    return {r["material_codigo"]: dict(r) for r in con.execute("select * from materiais_estoque")}


def ultimo_preco(con, hoje):
    """Último preço pago por material antes de hoje, com fornecedor e data."""
    ult = {}
    for r in con.execute("""select i.material_codigo, i.preco_unitario, p.data_pedido, p.fornecedor_id, p.numero_pedido
                            from itens_pedido_compra i join pedidos_compra p on p.numero_pedido = i.numero_pedido
                            where p.data_pedido <= ? order by p.data_pedido, p.numero_pedido""", (hoje.isoformat(),)):
        ult[r["material_codigo"]] = dict(r)
    return ult


# --------------------------------------------------------------------------- #
# 1. nova cotação
# --------------------------------------------------------------------------- #
def gerar_modelo(destino, con, hoje):
    """Planilha em branco para uma nova cotação, já com os materiais abaixo do ponto de reposição."""
    mats = materiais(con)
    forn = fornecedores(con)
    wb = Workbook()
    ws = wb.active
    ws.title = "Solicitação"
    ws.append(["numero_solicitacao", f"SC-{hoje.year}-XXXX"])
    ws.append(["data_solicitacao", hoje])
    ws.append(["solicitante", ""])
    ws.append([])
    ws.append(["material_codigo", "descricao", "unidade", "quantidade", "data_necessaria"])
    for m in mats.values():
        if m["estoque_atual"] < m["estoque_minimo"] * 1.3:
            falta = m["estoque_minimo"] + m["consumo_medio_mensal"] - m["estoque_atual"]
            q = math.ceil(falta / 50) * 50 if m["unidade"] == "kg" else math.ceil(falta)
            urgente = m["estoque_atual"] < m["estoque_minimo"]
            ws.append([m["material_codigo"], m["descricao"], m["unidade"], q,
                       hoje + dt.timedelta(days=12 if urgente else 25)])
    wp = wb.create_sheet("Propostas")
    wp.append(["fornecedor_id", "material_codigo", "preco_unitario", "ipi_pct", "frete_total_proposta",
               "prazo_entrega_dias", "condicao_pagamento", "validade_proposta"])
    wi = wb.create_sheet("Instruções")
    for linha in [
        "Na aba Solicitação, confira os materiais e as quantidades (vêm dos itens abaixo do ponto de reposição).",
        "Na aba Propostas, uma linha por fornecedor e material cotado. Material que o fornecedor não cotou: não lance.",
        "frete_total_proposta: valor do frete FOB da proposta inteira (repita o mesmo valor em todas as linhas do fornecedor; 0 se CIF).",
        "condicao_pagamento: como no cadastro, por exemplo '28 dias', '28/56 dias', '30/60/90 dias' ou 'À vista'.",
        "Fornecedores cadastrados: " + ", ".join(f"{k} {v['razao_social']}" for k, v in forn.items()
                                                 if v.get("tipo") == "Materiais"),
    ]:
        wi.append([linha])
    wi.column_dimensions["A"].width = 140
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)
    return destino


def ler_propostas(caminho):
    wb = load_workbook(caminho, data_only=True)
    ws = wb["Solicitação"]
    cab = {ws.cell(i, 1).value: ws.cell(i, 2).value for i in range(1, 4)}
    itens = []
    for row in ws.iter_rows(min_row=6, values_only=True):
        if row and row[0]:
            itens.append({"codigo": row[0], "descricao": row[1], "unidade": row[2], "quantidade": float(row[3]),
                          "necessario": data(row[4])})
    props = []
    wp = wb["Propostas"]
    nomes = [c.value for c in wp[1]]
    for row in wp.iter_rows(min_row=2, values_only=True):
        if row and row[0]:
            props.append(dict(zip(nomes, row)))
    return {"numero": cab.get("numero_solicitacao"), "data": data(cab.get("data_solicitacao")),
            "solicitante": cab.get("solicitante") or "", "itens": itens, "propostas": props}


def montar_mapa(sol, con, hoje):
    forn_cad = fornecedores(con)
    mats = materiais(con)
    ult = ultimo_preco(con, hoje)
    itens = {i["codigo"]: i for i in sol["itens"]}

    # proposta de cada fornecedor
    por_forn = defaultdict(lambda: {"linhas": {}})
    for p in sol["propostas"]:
        f = por_forn[p["fornecedor_id"]]
        f["id"] = p["fornecedor_id"]
        f["nome"] = forn_cad.get(p["fornecedor_id"], {}).get("razao_social", p["fornecedor_id"])
        f["cidade"] = "{cidade}/{uf}".format(**forn_cad[p["fornecedor_id"]]) if p["fornecedor_id"] in forn_cad else ""
        f["frete"] = float(p.get("frete_total_proposta") or 0)
        f["prazo"] = int(p["prazo_entrega_dias"])
        f["condicao"] = p["condicao_pagamento"]
        f["validade"] = data(p.get("validade_proposta"))
        f["fator_vp"] = fator_vp(p["condicao_pagamento"])
        f["entrega"] = hoje + dt.timedelta(days=f["prazo"])
        if p["material_codigo"] not in itens:
            continue
        q = itens[p["material_codigo"]]["quantidade"]
        bruto = float(p["preco_unitario"]) * q
        ipi = bruto * float(p.get("ipi_pct") or 0) / 100
        f["linhas"][p["material_codigo"]] = {"unitario": float(p["preco_unitario"]), "ipi_pct": float(p.get("ipi_pct") or 0),
                                              "total": round(bruto + ipi, 2)}
    fs = list(por_forn.values())
    for f in fs:
        f["cobre"] = [c for c in itens if c in f["linhas"]]
        f["faltam"] = [c for c in itens if c not in f["linhas"]]
        f["subtotal"] = round(sum(l["total"] for l in f["linhas"].values()), 2)
        f["total"] = round(f["subtotal"] + f["frete"], 2)
        f["efetivo"] = round(f["total"] * f["fator_vp"], 2)
        f["atrasa"] = [c for c in f["cobre"] if itens[c]["necessario"] and f["entrega"] > itens[c]["necessario"]]
        f["vencida"] = bool(f["validade"] and f["validade"] < hoje)

    # cada item: quem é mais barato no custo efetivo (preço + IPI, a valor presente)
    for c, it in itens.items():
        ofertas = [(f["linhas"][c]["total"] * f["fator_vp"], f["id"]) for f in fs if c in f["linhas"]]
        no_prazo = [o for o in ofertas if c not in next(f for f in fs if f["id"] == o[1])["atrasa"]]
        it["melhor"] = min(no_prazo or ofertas)[1] if ofertas else None
        it["menor_nominal"] = min(((f["linhas"][c]["unitario"], f["id"]) for f in fs if c in f["linhas"]), default=(None, None))[1]
        ref = ult.get(c)
        it["ultimo"] = {"preco": ref["preco_unitario"], "data": ref["data_pedido"], "fornecedor": ref["fornecedor_id"]} if ref else None
        it["custo_medio"] = mats.get(c, {}).get("custo_medio")
        it["estoque"] = {k: mats[c][k] for k in ("estoque_atual", "estoque_minimo", "consumo_medio_mensal")} if c in mats else None

    # cenários: todas as combinações de fornecedores; cada item vai para o mais barato da combinação
    validos = [f for f in fs if not f["vencida"]]
    cenarios = []
    for n in range(1, len(validos) + 1):
        for grupo in itertools.combinations(validos, n):
            escolha, total, efetivo, atrasos = {}, 0.0, 0.0, []
            for c, it in itens.items():
                opcoes = [f for f in grupo if c in f["linhas"]]
                if not opcoes:
                    escolha = None
                    break
                f = min(opcoes, key=lambda f: (c in f["atrasa"], f["linhas"][c]["total"] * f["fator_vp"]))
                escolha[c] = f["id"]
                total += f["linhas"][c]["total"]
                efetivo += f["linhas"][c]["total"] * f["fator_vp"]
                if c in f["atrasa"]:
                    atrasos.append(c)
            if escolha is None:
                continue
            usados = {f["id"]: f for f in grupo if f["id"] in escolha.values()}
            if len(usados) < len(grupo):
                continue   # combinação com fornecedor que não ganhou nenhum item é a mesma de uma menor
            frete = sum(f["frete"] for f in usados.values())
            total += frete
            efetivo += sum(f["frete"] * f["fator_vp"] for f in usados.values())
            cenarios.append({"fornecedores": list(usados), "escolha": escolha, "total": round(total, 2),
                             "efetivo": round(efetivo, 2), "atrasos": atrasos, "pedidos": len(usados)})
    # melhor: entrega tudo a tempo e tem o menor custo efetivo; empate prático (< 0,5%) favorece menos pedidos
    cenarios.sort(key=lambda s: (bool(s["atrasos"]), s["efetivo"]))
    if cenarios:
        melhor = cenarios[0]
        for s in cenarios[1:]:
            if not s["atrasos"] and s["pedidos"] < melhor["pedidos"] and s["efetivo"] <= melhor["efetivo"] * 1.005:
                melhor = s
        melhor["recomendado"] = True
    unicos = [s for s in cenarios if s["pedidos"] == 1]
    menor_nominal = min(unicos, key=lambda s: s["total"]) if unicos else None

    referencia_ult = sum(it["ultimo"]["preco"] * it["quantidade"] for it in itens.values() if it["ultimo"])
    rec = next((s for s in cenarios if s.get("recomendado")), None)
    valor_rec_comparavel = sum(next(f for f in fs if f["id"] == rec["escolha"][c])["linhas"][c]["total"]
                               for c, it in itens.items() if it["ultimo"]) if rec else 0
    return {"numero": sol["numero"], "data": sol["data"], "solicitante": sol["solicitante"], "hoje": hoje,
            "itens": list(itens.values()), "fornecedores": sorted(fs, key=lambda f: f["efetivo"]), "cenarios": cenarios,
            "recomendado": rec, "menor_nominal": menor_nominal,
            "vs_ultimo": (valor_rec_comparavel / referencia_ult - 1) * 100 if referencia_ult else None,
            "alcada": alcada(rec["total"]) if rec else None}


def texto_recomendacao(m):
    rec = m["recomendado"]
    if not rec:
        return "Nenhuma combinação de propostas cobre todos os itens. Pedir cotação dos itens que faltam."
    nomes = {f["id"]: f["nome"] for f in m["fornecedores"]}
    if rec["pedidos"] == 1:
        frase = f"Comprar tudo de {nomes[rec['fornecedores'][0]]}"
    else:
        partes = []
        for fid in rec["fornecedores"]:
            cods = [c for c, f in rec["escolha"].items() if f == fid]
            partes.append(f"{nomes[fid]} ({', '.join(cods)})")
        frase = "Dividir a compra: " + " e ".join(partes)
    frase += f", por {brl(rec['total'])}."
    mn = m["menor_nominal"]
    if mn and mn["fornecedores"] != rec["fornecedores"]:
        dif = mn["efetivo"] - rec["efetivo"]
        motivo = []
        if mn["atrasos"]:
            motivo.append(f"não entrega {len(mn['atrasos'])} {'item' if len(mn['atrasos']) == 1 else 'itens'} a tempo")
        if dif > 0:
            motivo.append(f"custa {brl(dif)} a mais quando se considera a condição de pagamento")
        if motivo:
            frase += (f" A proposta de menor preço no papel ({nomes[mn['fornecedores'][0]]}, {brl(mn['total'])}) "
                      + " e ".join(motivo) + ".")
    if m["vs_ultimo"] is not None:
        frase += f" Em relação ao último preço pago pelos mesmos materiais, a variação é de {pct(m['vs_ultimo'])}."
    frase += f" Pela alçada, a aprovação é de: {m['alcada']}."
    return frase


# --------------------------------------------------------------------------- #
# 2. histórico
# --------------------------------------------------------------------------- #
def analisar_historico(con, hoje):
    forn = fornecedores(con)
    cot = defaultdict(list)
    for r in con.execute("select * from cotacoes order by numero_pedido_compra, cotacao_id"):
        cot[r["numero_pedido_compra"]].append(dict(r))
    datas_pc = {r["numero_pedido"]: r["data_pedido"] for r in con.execute("select numero_pedido, data_pedido from pedidos_compra")}

    decisoes = []
    for pc, cs in cot.items():
        for c in cs:
            c["efetivo"] = c["valor_total_cotado"] * fator_vp(c["condicao_pagamento"])
        esc = next(c for c in cs if c["escolhida"] == "Sim")
        nominal = min(cs, key=lambda c: c["valor_total_cotado"])
        efetivo = min(cs, key=lambda c: c["efetivo"])
        decisoes.append({
            "pedido": pc, "data": datas_pc.get(pc), "escolhido": esc["fornecedor_id"],
            "escolhido_nome": forn[esc["fornecedor_id"]]["razao_social"], "motivo": esc["motivo_escolha"],
            "valor": esc["valor_total_cotado"], "cotacoes": len(cs),
            "menor_nominal": nominal["fornecedor_id"], "menor_efetivo": efetivo["fornecedor_id"],
            "premio_prazo": round(esc["valor_total_cotado"] - nominal["valor_total_cotado"], 2) if esc is not nominal else 0.0,
            "dias_ganhos": nominal["prazo_entrega_dias"] - esc["prazo_entrega_dias"] if esc is not nominal else 0,
            # só para quem escolheu pelo preço: quem escolheu pelo prazo já aparece no prêmio por prazo
            "perda_efetiva": round(esc["efetivo"] - efetivo["efetivo"], 2)
            if esc is not efetivo and esc["motivo_escolha"] == "Menor preço" else 0.0,
            "melhor_efetivo_nome": forn[efetivo["fornecedor_id"]]["razao_social"],
            "condicoes": " | ".join(f"{c['fornecedor_id']}: {brl(c['valor_total_cotado'])} em {c['condicao_pagamento']}, "
                                    f"{c['prazo_entrega_dias']} dias" for c in cs),
        })

    # compras sem cotação x preço de referência do mesmo material na mesma época
    itens = [dict(r) for r in con.execute("""
        select i.*, p.data_pedido, p.fornecedor_id from itens_pedido_compra i
        join pedidos_compra p on p.numero_pedido = i.numero_pedido order by p.data_pedido""")]
    por_mat = defaultdict(list)
    for i in itens:
        por_mat[i["material_codigo"]].append(i)
    sem_cot, total_sem_cot = [], 0.0
    pedidos_sem = {i["numero_pedido"] for i in itens if i["numero_pedido"] not in cot}
    for i in itens:
        if i["numero_pedido"] in cot:
            continue
        total_sem_cot += i["valor_total"]
        d = data(i["data_pedido"])
        viz = [j for j in por_mat[i["material_codigo"]] if j is not i
               and abs((data(j["data_pedido"]) - d).days) <= JANELA_REF]
        if len(viz) < 2:
            continue
        # referência: a mediana do que a empresa pagou pelo mesmo material na mesma época
        viz.sort(key=lambda j: j["preco_unitario"])
        ref = viz[(len(viz) - 1) // 2]
        if i["preco_unitario"] > ref["preco_unitario"] * (1 + TOLERANCIA):
            sem_cot.append({"pedido": i["numero_pedido"], "data": i["data_pedido"], "fornecedor": i["fornecedor_id"],
                            "fornecedor_nome": forn[i["fornecedor_id"]]["razao_social"],
                            "material": i["material_codigo"], "descricao": i["descricao"], "unidade": i["unidade"],
                            "quantidade": i["quantidade"], "preco": i["preco_unitario"],
                            "referencia": ref["preco_unitario"], "ref_pedido": ref["numero_pedido"],
                            "ref_data": ref["data_pedido"], "ref_fornecedor": ref["fornecedor_id"],
                            "acima_pct": round((i["preco_unitario"] / ref["preco_unitario"] - 1) * 100, 1),
                            "excesso": round((i["preco_unitario"] - ref["preco_unitario"]) * i["quantidade"], 2)})
    sem_cot.sort(key=lambda x: -x["excesso"])

    # fornecedores: volume, cotações, pontualidade
    score = {}
    for r in con.execute("""
        select p.fornecedor_id, count(*) pedidos, sum(p.valor_total) valor,
               sum(case when n.data_entrada > p.data_entrega_prevista then 1 else 0 end) atrasos,
               count(n.chave_acesso) entregas,
               avg(case when n.data_entrada > p.data_entrega_prevista
                        then julianday(n.data_entrada) - julianday(p.data_entrega_prevista) end) atraso_medio
        from pedidos_compra p left join nf_entrada n on n.numero_pedido_compra = p.numero_pedido
        group by p.fornecedor_id"""):
        f = forn[r["fornecedor_id"]]
        score[r["fornecedor_id"]] = {"id": r["fornecedor_id"], "nome": f["razao_social"], "categoria": f["categoria"],
                                     "cidade": f"{f['cidade']}/{f['uf']}", "condicao": f["condicao_pagamento"],
                                     "pedidos": r["pedidos"], "valor": round(r["valor"], 2),
                                     "entregas": r["entregas"], "atrasos": r["atrasos"],
                                     "pontualidade": round((1 - r["atrasos"] / r["entregas"]) * 100, 1) if r["entregas"] else None,
                                     "atraso_medio": round(r["atraso_medio"] or 0, 1),
                                     "cotou": 0, "venceu": 0}
    for cs in cot.values():
        for c in cs:
            s = score[c["fornecedor_id"]]
            s["cotou"] += 1
            s["venceu"] += c["escolhida"] == "Sim"
    for s in score.values():
        s["taxa_vitoria"] = round(s["venceu"] / s["cotou"] * 100, 1) if s["cotou"] else None
    fs = sorted(score.values(), key=lambda s: (s["categoria"], -s["valor"]))

    mensal = defaultdict(lambda: [0.0, 0.0])
    for i in itens:
        mensal[i["data_pedido"][:7]][0 if i["numero_pedido"] in cot else 1] += i["valor_total"]
    mensal = [{"mes": mes, "com": round(v[0], 2), "sem": round(v[1], 2)} for mes, v in sorted(mensal.items())]
    n_ped = len({i["numero_pedido"] for i in itens})
    k = {
        "processos": len(decisoes), "pedidos": n_ped,
        "pct_cotados": round(len(decisoes) / n_ped * 100, 1),
        "pedidos_sem_cotacao": len(pedidos_sem), "valor_sem_cotacao": round(total_sem_cot, 2),
        "por_prazo": sum(1 for d in decisoes if d["premio_prazo"] > 0),
        "premio_prazo": round(sum(d["premio_prazo"] for d in decisoes), 2),
        "mudaria": sum(1 for d in decisoes if d["perda_efetiva"] > 0),
        "perda_efetiva": round(sum(d["perda_efetiva"] for d in decisoes), 2),
        "alertas_sem_cot": len(sem_cot), "excesso_sem_cot": round(sum(x["excesso"] for x in sem_cot), 2),
    }
    return {"decisoes": decisoes, "sem_cotacao": sem_cot, "fornecedores": fs, "k": k, "mensal": mensal}


# --------------------------------------------------------------------------- #
# planilhas
# --------------------------------------------------------------------------- #
VERDE, CLARO, CINZA = "1F5130", "E0F0E5", "F2F4F2"
FINO = Side(style="thin", color="D0D7D1")
MOEDA = 'R$ #,##0.00'


def cabecalho(ws, linha, colunas):
    for j, nome in enumerate(colunas, 1):
        c = ws.cell(linha, j, nome)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=VERDE)
        c.alignment = Alignment(vertical="center", wrap_text=True, horizontal="center")


def gerar_mapa_xlsx(destino, m):
    wb = Workbook()
    ws = wb.active
    ws.title = "Mapa"
    fs = m["fornecedores"]
    ws["A1"] = f"Mapa comparativo de cotações · {m['numero']}"
    ws["A1"].font = Font(bold=True, size=14, color=VERDE)
    ws["A2"] = (f"Metalúrgica Modelo Ltda. · solicitação de {m['data']:%d/%m/%Y} · mapa em {m['hoje']:%d/%m/%Y} · "
                f"custo do dinheiro {TAXA_MES * 100:.1f}% a.m.".replace(".", ",", 1))
    l = 4
    cols = ["Código", "Material", "Un", "Qtd", "Necessário em", "Último preço"]
    ws.cell(l, 1)
    cabecalho(ws, l, cols + [f"{f['id']}\n{f['nome']}" for f in fs])
    ws.row_dimensions[l].height = 46
    rec = m["recomendado"]
    for it in m["itens"]:
        l += 1
        ws.append([])
        vals = [it["codigo"], it["descricao"], it["unidade"], it["quantidade"], it["necessario"],
                it["ultimo"]["preco"] if it["ultimo"] else None]
        for j, v in enumerate(vals, 1):
            ws.cell(l, j, v)
        ws.cell(l, 5).number_format = "DD/MM/YYYY"
        ws.cell(l, 6).number_format = MOEDA
        for j, f in enumerate(fs, len(cols) + 1):
            c = ws.cell(l, j)
            if it["codigo"] in f["linhas"]:
                c.value = f["linhas"][it["codigo"]]["unitario"]
                c.number_format = MOEDA
                if rec and rec["escolha"].get(it["codigo"]) == f["id"]:
                    c.fill = PatternFill("solid", fgColor=CLARO)
                    c.font = Font(bold=True, color=VERDE)
            else:
                c.value = "não cotou"
                c.font = Font(italic=True, color="8A958D")
            c.alignment = Alignment(horizontal="right")
    l += 2
    linhas_resumo = [
        ("Subtotal (preço + IPI)", lambda f: f["subtotal"], MOEDA),
        ("Frete", lambda f: f["frete"], MOEDA),
        ("Total da proposta", lambda f: f["total"], MOEDA),
        ("Condição de pagamento", lambda f: f["condicao"], None),
        ("Custo efetivo (valor presente)", lambda f: f["efetivo"], MOEDA),
        ("Prazo de entrega (dias)", lambda f: f["prazo"], None),
        ("Entrega prevista", lambda f: f["entrega"], "DD/MM/YYYY"),
        ("Itens que chegam depois do necessário", lambda f: ", ".join(f["atrasa"]) or "nenhum", None),
        ("Itens não cotados", lambda f: ", ".join(f["faltam"]) or "nenhum", None),
        ("Validade da proposta", lambda f: f["validade"], "DD/MM/YYYY"),
    ]
    for rot, fn, fmt in linhas_resumo:
        ws.cell(l, 1, rot).font = Font(bold=True)
        ws.merge_cells(start_row=l, start_column=1, end_row=l, end_column=len(cols))
        for j, f in enumerate(fs, len(cols) + 1):
            c = ws.cell(l, j, fn(f))
            if fmt:
                c.number_format = fmt
            c.alignment = Alignment(horizontal="right", wrap_text=True)
            if rot.startswith("Custo efetivo"):
                c.font = Font(bold=True)
        l += 1
    l += 1
    ws.cell(l, 1, "Recomendação").font = Font(bold=True, size=12, color=VERDE)
    l += 1
    ws.cell(l, 1, texto_recomendacao(m)).alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=l, start_column=1, end_row=l, end_column=len(cols) + len(fs))
    ws.row_dimensions[l].height = 75
    l += 2
    ws.cell(l, 1, "Aprovação").font = Font(bold=True, size=12, color=VERDE)
    for nome in ["Comprador", "Gerente administrativo", "Diretoria"]:
        l += 1
        ws.cell(l, 1, nome + (" (alçada deste valor)" if nome == m["alcada"] else ""))
        ws.cell(l, 2, "Assinatura: ____________________     Data: ___/___/______")
    larg = [10, 34, 5, 9, 13, 13] + [22] * len(fs)
    for j, w in enumerate(larg, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    wc = wb.create_sheet("Cenários")
    cabecalho(wc, 1, ["Fornecedores", "Pedidos", "Total", "Custo efetivo", "Diferença para o recomendado",
                      "Itens que atrasam", "Recomendado"])
    for s in m["cenarios"]:
        wc.append([" + ".join(s["fornecedores"]), s["pedidos"], s["total"], s["efetivo"],
                   s["efetivo"] - rec["efetivo"] if rec else None, ", ".join(s["atrasos"]) or "nenhum",
                   "Sim" if s.get("recomendado") else ""])
    for row in wc.iter_rows(min_row=2):
        for c in row[2:5]:
            c.number_format = MOEDA
    for j, w in enumerate([26, 9, 16, 16, 22, 22, 13], 1):
        wc.column_dimensions[get_column_letter(j)].width = w
    wb.save(destino)


def aba(wb, titulo, colunas, linhas, moeda=(), datas=(), larguras=None):
    ws = wb.create_sheet(titulo)
    cabecalho(ws, 1, colunas)
    for lnh in linhas:
        ws.append(lnh)
    for j, nome in enumerate(colunas, 1):
        letra = get_column_letter(j)
        for c in ws[letra][1:]:
            if nome in moeda:
                c.number_format = MOEDA
            elif nome in datas:
                c.number_format = "DD/MM/YYYY"
        ws.column_dimensions[letra].width = (larguras or {}).get(nome) or min(50, max(10, *(len(str(c.value or "")) + 2 for c in ws[letra])))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def gerar_historico_xlsx(destino, h):
    wb = Workbook()
    wb.remove(wb.active)
    k = h["k"]
    ws = wb.create_sheet("Resumo")
    ws["A1"] = "Histórico de cotações e compras"
    ws["A1"].font = Font(bold=True, size=14, color=VERDE)
    for i, (rot, v) in enumerate([
            ("Pedidos de compra de materiais", k["pedidos"]), ("Pedidos com cotação", k["processos"]),
            ("% de pedidos cotados", k["pct_cotados"]), ("Valor comprado sem cotação", k["valor_sem_cotacao"]),
            ("Escolhas por prazo (não pelo menor preço)", k["por_prazo"]), ("Valor pago a mais por prazo", k["premio_prazo"]),
            ("Decisões que mudariam com o custo de pagamento", k["mudaria"]),
            ("Diferença em valor presente dessas decisões", k["perda_efetiva"]),
            (f"Itens sem cotação mais de {TOLERANCIA * 100:.0f}% acima da referência", k["alertas_sem_cot"]),
            ("Valor pago acima da referência", k["excesso_sem_cot"])], 3):
        ws.cell(i, 1, rot).font = Font(bold=True)
        c = ws.cell(i, 2, v)
        if isinstance(v, float) and ("Valor" in rot or "Diferença" in rot):
            c.number_format = MOEDA
    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 18
    aba(wb, "Decisões", ["Pedido", "Data", "Escolhido", "Motivo", "Valor", "Pago a mais por prazo", "Dias ganhos",
                         "Melhor em valor presente", "Diferença em valor presente", "Propostas"],
        [[d["pedido"], data(d["data"]), d["escolhido_nome"], d["motivo"], d["valor"], d["premio_prazo"], d["dias_ganhos"],
          d["melhor_efetivo_nome"], d["perda_efetiva"], d["condicoes"]] for d in h["decisoes"]],
        moeda={"Valor", "Pago a mais por prazo", "Diferença em valor presente"}, datas={"Data"}, larguras={"Propostas": 90})
    aba(wb, "Sem cotação acima do preço", ["Pedido", "Data", "Fornecedor", "Material", "Qtd", "Un", "Preço pago",
                                           "Referência", "Pedido de referência", "% acima", "Pago a mais"],
        [[x["pedido"], data(x["data"]), x["fornecedor_nome"], x["descricao"], x["quantidade"], x["unidade"], x["preco"],
          x["referencia"], f"{x['ref_pedido']} ({x['ref_fornecedor']}, {data(x['ref_data']):%d/%m/%Y})", x["acima_pct"],
          x["excesso"]] for x in h["sem_cotacao"]],
        moeda={"Preço pago", "Referência", "Pago a mais"}, datas={"Data"})
    aba(wb, "Fornecedores", ["Fornecedor", "Categoria", "Cidade", "Condição", "Pedidos", "Valor comprado", "Entregas",
                             "Atrasos", "Pontualidade %", "Atraso médio (dias)", "Cotou", "Venceu", "% vitória"],
        [[s["nome"], s["categoria"], s["cidade"], s["condicao"], s["pedidos"], s["valor"], s["entregas"], s["atrasos"],
          s["pontualidade"], s["atraso_medio"], s["cotou"], s["venceu"], s["taxa_vitoria"]] for s in h["fornecedores"]],
        moeda={"Valor comprado"})
    wb.save(destino)


# --------------------------------------------------------------------------- #
# painel
# --------------------------------------------------------------------------- #
def gerar_painel(destino, m, h):
    iso = lambda d: data(d).isoformat() if d else None
    dados = {
        "gerado_em": f"{dt.datetime.now():%d/%m/%Y %H:%M}", "hoje": m["hoje"].isoformat(), "taxa": TAXA_MES,
        "tolerancia": TOLERANCIA, "janela": JANELA_REF,
        "mapa": {
            "numero": m["numero"], "data": iso(m["data"]), "solicitante": m["solicitante"], "alcada": m["alcada"],
            "vs_ultimo": m["vs_ultimo"], "texto": texto_recomendacao(m),
            "itens": [{"c": i["codigo"], "d": i["descricao"], "u": i["unidade"], "q": i["quantidade"],
                       "nec": iso(i["necessario"]), "ult": i["ultimo"] and {"p": i["ultimo"]["preco"], "d": i["ultimo"]["data"],
                                                                         "f": i["ultimo"]["fornecedor"]},
                       "est": i["estoque"]} for i in m["itens"]],
            "fornecedores": [{"id": f["id"], "nome": f["nome"], "cidade": f["cidade"], "frete": f["frete"],
                              "prazo": f["prazo"], "entrega": iso(f["entrega"]), "condicao": f["condicao"],
                              "fator": round(f["fator_vp"], 4), "subtotal": f["subtotal"], "total": f["total"],
                              "efetivo": f["efetivo"], "atrasa": f["atrasa"], "faltam": f["faltam"],
                              "linhas": f["linhas"]} for f in m["fornecedores"]],
            "cenarios": [{"f": s["fornecedores"], "esc": s["escolha"], "total": s["total"], "efetivo": s["efetivo"],
                          "atrasos": s["atrasos"], "rec": bool(s.get("recomendado"))} for s in m["cenarios"]],
            "menor_nominal": m["menor_nominal"]["fornecedores"] if m["menor_nominal"] else None,
        },
        "hist": {"k": h["k"],
                 "decisoes": [d for d in h["decisoes"] if d["premio_prazo"] > 0 or d["perda_efetiva"] > 0],
                 "sem_cotacao": h["sem_cotacao"][:40],
                 "fornecedores": h["fornecedores"], "mensal": h["mensal"]},
    }
    js = json.dumps(dados, ensure_ascii=False, default=str).replace("</", "<\\/")
    logo = LOGO.read_text(encoding="utf-8").replace("<svg ", '<svg class="logo" ', 1)
    modelo = (AQUI / "painel_modelo.html").read_text(encoding="utf-8")
    destino.write_text(modelo.replace("/*__DADOS__*/null", js).replace("<!--__LOGO__-->", logo), encoding="utf-8")


def executar(propostas=EXEMPLO, hoje=HOJE_PADRAO):
    hoje = dt.date.fromisoformat(hoje)
    con = abrir_base()
    m = montar_mapa(ler_propostas(propostas), con, hoje)
    h = analisar_historico(con, hoje)
    con.close()
    return m, h


def main():
    ap = argparse.ArgumentParser(description="Mapa comparativo de cotações.")
    ap.add_argument("--propostas", type=Path, default=EXEMPLO, help="planilha com a solicitação e as propostas")
    ap.add_argument("--modelo", action="store_true", help="cria a planilha em branco para uma nova cotação")
    ap.add_argument("--hoje", default=HOJE_PADRAO, help="data de referência AAAA-MM-DD")
    ap.add_argument("--saida", type=Path, default=AQUI / "saida")
    args = ap.parse_args()
    if args.modelo:
        con = abrir_base()
        print("Modelo:", gerar_modelo(AQUI / "entrada" / "nova_cotacao.xlsx", con, dt.date.fromisoformat(args.hoje)))
        return
    m, h = executar(args.propostas, args.hoje)
    args.saida.mkdir(parents=True, exist_ok=True)
    mapa = args.saida / f"mapa_{m['numero']}.xlsx"
    gerar_mapa_xlsx(mapa, m)
    gerar_historico_xlsx(args.saida / "historico_compras.xlsx", h)
    gerar_painel(args.saida / "painel.html", m, h)
    print(f"Cotação {m['numero']}: {len(m['itens'])} itens, {len(m['fornecedores'])} propostas, {len(m['cenarios'])} cenários")
    for f in m["fornecedores"]:
        print(f"  {f['id']} {f['nome'][:32]:32} total {brl(f['total']):>14}  efetivo {brl(f['efetivo']):>14}  "
              f"{f['condicao']:14} {f['prazo']:>2} dias  falta {f['faltam'] or '-'}  atrasa {f['atrasa'] or '-'}")
    print("  " + texto_recomendacao(m))
    k = h["k"]
    print(f"Histórico: {k['processos']} de {k['pedidos']} pedidos cotados ({k['pct_cotados']}%)")
    print(f"  escolhas por prazo     {k['por_prazo']} (pago a mais {brl(k['premio_prazo'])})")
    print(f"  mudariam com o custo de pagamento  {k['mudaria']} ({brl(k['perda_efetiva'])} em valor presente)")
    print(f"  sem cotação acima da referência     {k['alertas_sem_cot']} itens ({brl(k['excesso_sem_cot'])})")
    print(f"Mapa:      {mapa}")
    print(f"Histórico: {args.saida / 'historico_compras.xlsx'}")
    print(f"Painel:    {args.saida / 'painel.html'}")


if __name__ == "__main__":
    main()
