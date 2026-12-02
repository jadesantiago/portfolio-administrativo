#!/usr/bin/env python3
"""
Relatório de análise comercial para a diretoria, escrito automaticamente.

Lê vendas, notas, pedidos, clientes e CRM e escreve um relatório mensal
acumulado no ano (comparando com o mesmo período do ano anterior), com texto,
gráficos, tabelas e recomendações. Todo número do texto é calculado; as frases
mudam conforme os números (crescimento ou queda, concentração alta ou baixa,
prazo bom ou ruim etc.).

Saídas em ./saida:
    relatorio_comercial_<AAAA-MM>.html    o relatório (abre no navegador)
    relatorio_comercial_<AAAA-MM>.xlsx    as tabelas por trás de cada número

Uso:
    python gerar_relatorio.py                 -> mês de referência novembro/2026
    python gerar_relatorio.py --mes 2026-06   -> outro mês
"""
import argparse
import datetime as dt
import html
import sqlite3
import subprocess
import tempfile
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parents[1] / "base-de-dados" / "dados"
MESES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]
MESES_LONGO = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
               "outubro", "novembro", "dezembro"]
LINHA = {"Fábrica": "Fábricas completas", "Equipamentos": "Equipamentos", "Peças": "Peças de reposição"}
ORDEM_LINHA = ["Fábricas completas", "Equipamentos", "Peças de reposição"]


# --------------------------------------------------------------------------- #
# formatação em português
# --------------------------------------------------------------------------- #
def _br(s):
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def brl(v, casas=2):
    return ("-" if v < 0 else "") + "R$ " + _br(f"{abs(v):,.{casas}f}")


def mi(v):
    """Valor por extenso curto: R$ 14,6 milhões / R$ 850 mil."""
    a = abs(v)
    if a >= 1e6:
        x = _br(f"{a / 1e6:,.1f}")
        return f"R$ {x} {'milhão' if x == '1,0' else 'milhões'}"
    if a >= 1e3:
        return f"R$ {_br(f'{a / 1e3:,.0f}')} mil"
    return brl(a, 0)


def mi_curto(v):
    a = abs(v)
    if a >= 1e6:
        return f"R$ {_br(f'{a / 1e6:,.1f}')} mi"
    return f"R$ {_br(f'{a / 1e3:,.0f}')} mil"


def pct(x, casas=0):
    return _br(f"{x:.{casas}f}") + "%"


def var(x):
    if x is None:
        return "—"
    return ("+" if x >= 0 else "−") + pct(abs(x))


def num(n):
    return _br(f"{n:,.0f}")


def e(s):
    return html.escape(str(s))


def variacao(atual, anterior):
    return None if not anterior else (atual / anterior - 1) * 100


# --------------------------------------------------------------------------- #
# análise
# --------------------------------------------------------------------------- #
def analisar(mes_ref):
    ano, mes = map(int, mes_ref.split("-"))
    ref = (dt.date(ano + (mes == 12), mes % 12 + 1, 1) - dt.timedelta(days=1))
    ini, ini_ant = dt.date(ano, 1, 1), dt.date(ano - 1, 1, 1)
    ref_ant = dt.date(ano - 1, mes, ref.day if not (mes == 2 and ref.day == 29) else 28)
    con = sqlite3.connect(BASE / "metalurgica_modelo.sqlite")
    con.row_factory = sqlite3.Row
    q = lambda sql, *a: [dict(r) for r in con.execute(sql, a)]

    notas = q("""select n.numero_nf, n.data_emissao, n.valor_total_nf as valor, n.cliente_id, n.pedido_venda,
                        p.tipo_pedido, p.vendedor_id, p.valor_bruto, p.valor_desconto, p.data_pedido,
                        p.data_entrega_prevista, p.data_faturamento, c.razao_social, c.uf, c.pais, c.segmento
                 from nf_saida n join pedidos_venda p on p.numero_pedido = n.pedido_venda
                 join clientes c on c.cliente_id = n.cliente_id""")
    for n in notas:
        n["data"] = dt.date.fromisoformat(n["data_emissao"])
        n["linha"] = LINHA[n["tipo_pedido"]]
    at = [n for n in notas if ini <= n["data"] <= ref]
    an = [n for n in notas if ini_ant <= n["data"] <= ref_ant]
    soma = lambda ns: round(sum(n["valor"] for n in ns), 2)
    R = {"ref": ref, "ano": ano, "mes": mes, "ini": ini, "ref_ant": ref_ant,
         "fat": soma(at), "fat_ant": soma(an), "notas_qtd": len(at)}
    R["var"] = variacao(R["fat"], R["fat_ant"])
    R["fat_mes"] = soma(n for n in at if n["data"].month == mes)
    R["fat_mes_ant"] = soma(n for n in an if n["data"].month == mes)

    # mês a mês
    R["mensal"] = [(m, soma(n for n in at if n["data"].month == m), soma(n for n in an if n["data"].month == m))
                   for m in range(1, mes + 1)]

    # linhas de produto e margem estimada pelo custo padrão
    custo = {r["codigo"]: r["custo_padrao"] for r in q("select codigo, custo_padrao from produtos")}
    itens = defaultdict(float)
    for r in q("select numero_pedido, produto_codigo, quantidade from itens_pedido_venda"):
        itens[r["numero_pedido"]] += r["quantidade"] * custo[r["produto_codigo"]]
    R["linhas"] = []
    for l in ORDEM_LINHA:
        a = [n for n in at if n["linha"] == l]
        b = [n for n in an if n["linha"] == l]
        c = sum(itens[n["pedido_venda"]] for n in a)
        R["linhas"].append({"linha": l, "fat": soma(a), "fat_ant": soma(b), "var": variacao(soma(a), soma(b)),
                            "part": soma(a) / R["fat"] * 100 if R["fat"] else 0, "pedidos": len(a),
                            "ticket": soma(a) / len(a) if a else 0,
                            "margem": (1 - c / soma(a)) * 100 if soma(a) else None})
    R["margem_total"] = (1 - sum(itens[n["pedido_venda"]] for n in at) / R["fat"]) * 100 if R["fat"] else None

    # prazo de entrega dos pedidos faturados no período
    R["prazo"] = []
    for l in ORDEM_LINHA:
        a = [n for n in at if n["linha"] == l]
        atrasados = [(dt.date.fromisoformat(n["data_faturamento"]) - dt.date.fromisoformat(n["data_entrega_prevista"])).days
                     for n in a if n["data_faturamento"] > n["data_entrega_prevista"]]
        R["prazo"].append({"linha": l, "pedidos": len(a),
                           "no_prazo": (len(a) - len(atrasados)) / len(a) * 100 if a else None,
                           "atraso_medio": sum(atrasados) / len(atrasados) if atrasados else 0,
                           "atrasados": len(atrasados)})
    tot_ped = sum(p["pedidos"] for p in R["prazo"])
    R["no_prazo_geral"] = sum(p["pedidos"] * (p["no_prazo"] or 0) for p in R["prazo"]) / tot_ped if tot_ped else 0

    # carteira em aberto no fim do mês e cancelamentos do período
    peds = q("select * from pedidos_venda")
    cart = [p for p in peds if p["data_pedido"] <= ref.isoformat() and p["status"] != "Cancelado"
            and (p["data_faturamento"] is None or p["data_faturamento"] > ref.isoformat())]
    R["carteira"] = round(sum(p["valor_total"] for p in cart), 2)
    R["carteira_qtd"] = len(cart)
    R["carteira_linha"] = {l: round(sum(p["valor_total"] for p in cart if LINHA[p["tipo_pedido"]] == l), 2)
                           for l in ORDEM_LINHA}
    prox = defaultdict(float)
    for p in cart:
        prox[p["data_entrega_prevista"][:7]] += p["valor_total"]
    R["carteira_meses"] = sorted(prox.items())[:4]
    canc = [p for p in peds if p["status"] == "Cancelado" and ini.isoformat() <= p["data_pedido"] <= ref.isoformat()]
    R["cancelados"] = {"qtd": len(canc), "valor": round(sum(p["valor_total"] for p in canc), 2),
                       "por_linha": Counter(LINHA[p["tipo_pedido"]] for p in canc)}

    # vendedores
    vend = q("select * from vendedores")
    leads = [l for l in q("select * from leads_crm") if l["data_entrada"] <= ref.isoformat()]
    leads_per = [l for l in leads if l["data_entrada"] >= ini.isoformat()]
    R["vendedores"] = []
    for v in vend:
        a = [n for n in at if n["vendedor_id"] == v["vendedor_id"]]
        b = [n for n in an if n["vendedor_id"] == v["vendedor_id"]]
        bruto = sum(n["valor_bruto"] for n in a)
        lg = [l for l in leads_per if l["vendedor_id"] == v["vendedor_id"]]
        ganhos, perdidos = sum(l["etapa"] == "Ganho" for l in lg), sum(l["etapa"] == "Perdido" for l in lg)
        R["vendedores"].append({
            "id": v["vendedor_id"], "nome": v["nome"], "regiao": v["regiao"], "fat": soma(a), "fat_ant": soma(b),
            # abaixo de R$ 200 mil no ano anterior a variação % não diz nada (ex.: +2.900%)
            "var": variacao(soma(a), soma(b)) if soma(b) >= 200000 else None, "pedidos": len(a), "ticket": soma(a) / len(a) if a else 0,
            "desconto": sum(n["valor_desconto"] for n in a) / bruto * 100 if bruto else 0,
            "desconto_valor": round(sum(n["valor_desconto"] for n in a), 2),
            "conversao": ganhos / (ganhos + perdidos) * 100 if ganhos + perdidos else None,
            "leads": len(lg)})
    bruto_tot = sum(n["valor_bruto"] for n in at)
    R["desconto_medio"] = sum(n["valor_desconto"] for n in at) / bruto_tot * 100 if bruto_tot else 0
    R["desconto_total"] = round(sum(n["valor_desconto"] for n in at), 2)

    # clientes
    por_cli = defaultdict(float)
    for n in at:
        por_cli[n["cliente_id"]] += n["valor"]
    ranking = sorted(por_cli.items(), key=lambda x: -x[1])
    nome = {c["cliente_id"]: c for c in q("select * from clientes")}
    R["clientes_ativos"] = len(ranking)
    R["top10"] = [(nome[c]["razao_social"], nome[c]["uf"], v, v / R["fat"] * 100) for c, v in ranking[:10]]
    R["top10_part"] = sum(x[3] for x in R["top10"])
    R["maior_cliente"] = R["top10"][0] if R["top10"] else None
    primeira = {}
    for n in sorted(notas, key=lambda n: n["data"]):
        primeira.setdefault(n["cliente_id"], n["data"])
    R["clientes_novos"] = sum(1 for c in por_cli if primeira[c] >= ini)
    # base instalada: comprou fábrica ou equipamento até o mês e nunca comprou peças
    ate_ref = [n for n in notas if n["data"] <= ref]
    tem_maquina = {n["cliente_id"] for n in ate_ref if n["linha"] != "Peças de reposição" and nome[n["cliente_id"]]["pais"] == "Brasil"}
    tem_pecas = {n["cliente_id"] for n in ate_ref if n["linha"] == "Peças de reposição"}
    R["sem_pecas"] = sorted(tem_maquina - tem_pecas)
    # clientes parados: compraram antes e nada nos últimos 12 meses
    corte = ref - dt.timedelta(days=365)
    hist = defaultdict(lambda: {"total": 0.0, "ultima": None})
    for n in ate_ref:
        h = hist[n["cliente_id"]]
        h["total"] += n["valor"]
        h["ultima"] = max(h["ultima"] or n["data"], n["data"])
    R["parados"] = sorted([(nome[c]["razao_social"], nome[c]["uf"], h["ultima"], h["total"])
                           for c, h in hist.items() if h["ultima"] < corte], key=lambda x: -x[3])

    # regiões
    por_uf, por_uf_ant = defaultdict(float), defaultdict(float)
    for n in at:
        por_uf["Exportação" if n["pais"] != "Brasil" else n["uf"]] += n["valor"]
    for n in an:
        por_uf_ant["Exportação" if n["pais"] != "Brasil" else n["uf"]] += n["valor"]
    R["ufs"] = sorted([(u, v, por_uf_ant.get(u, 0), variacao(v, por_uf_ant.get(u, 0)), v / R["fat"] * 100)
                       for u, v in por_uf.items()], key=lambda x: -x[1])
    R["fora_mg"] = 100 - next((x[4] for x in R["ufs"] if x[0] == "MG"), 0)

    # funil
    origens = defaultdict(lambda: [0, 0, 0])
    for l in leads_per:
        o = origens[l["origem"]]
        o[0] += 1
        o[1] += l["etapa"] == "Ganho"
        o[2] += l["etapa"] == "Perdido"
    R["origens"] = sorted([(o, t, g, p, g / (g + p) * 100 if g + p else None) for o, (t, g, p) in origens.items()],
                          key=lambda x: -(x[4] or 0))
    R["leads_qtd"] = len(leads_per)
    g = sum(x[2] for x in R["origens"])
    p = sum(x[3] for x in R["origens"])
    R["conversao_geral"] = g / (g + p) * 100 if g + p else 0
    R["motivos"] = Counter(l["motivo_perda"] for l in leads_per if l["etapa"] == "Perdido").most_common()
    abertos = [l for l in leads if l["etapa"] in ("Proposta enviada", "Negociação")]
    corte_crm = (ref - dt.timedelta(days=90)).isoformat()
    ativos = [l for l in abertos if l["data_ultimo_contato"] >= corte_crm]
    esquecidos = [l for l in abertos if l["data_ultimo_contato"] < corte_crm]
    R["pipeline"] = round(sum(l["valor_estimado"] for l in ativos), 2)
    R["pipeline_qtd"] = len(ativos)
    R["esquecidos"] = len(esquecidos)
    R["esquecidos_valor"] = round(sum(l["valor_estimado"] for l in esquecidos), 2)
    con.close()
    return R


# --------------------------------------------------------------------------- #
# texto
# --------------------------------------------------------------------------- #
def escrever(R):
    T = {}
    per = f"janeiro a {MESES_LONGO[R['mes'] - 1]} de {R['ano']}"
    per_ant = f"o mesmo período de {R['ano'] - 1}"
    T["periodo"], T["periodo_ant"] = per, per_ant
    lin = sorted(R["linhas"], key=lambda l: -(l["fat"] - l["fat_ant"]))
    motor = lin[0]
    cresce = R["var"] is not None and R["var"] >= 0

    # resumo executivo
    b = []
    if R["var"] is None:
        b.append(f"O faturamento de {per} foi de <b>{mi(R['fat'])}</b>.")
    else:
        b.append(f"O faturamento de {per} foi de <b>{mi(R['fat'])}</b>, "
                 f"{'alta' if cresce else 'queda'} de <b>{pct(abs(R['var']))}</b> sobre {per_ant} "
                 f"({mi(R['fat_ant'])}). {motor['linha']} {'respondem' if motor['linha'] != 'Equipamentos' else 'respondem'} "
                 f"pela maior parte da {'diferença' if cresce else 'perda'}: "
                 f"{mi(abs(motor['fat'] - motor['fat_ant']))} {'a mais' if motor['fat'] >= motor['fat_ant'] else 'a menos'}.")
    fab = next(p for p in R["prazo"] if p["linha"] == "Fábricas completas")
    perda_prazo = dict(R["motivos"]).get("Prazo de entrega", 0)
    top_motivo = R["motivos"][0][0] if R["motivos"] else None
    if R["no_prazo_geral"] < 80:
        frase = (f"Só <b>{pct(R['no_prazo_geral'])}</b> dos pedidos faturados saíram no prazo prometido ao cliente")
        if fab["no_prazo"] is not None:
            frase += f" (fábricas completas: {pct(fab['no_prazo'])})"
        frase += "."
        if top_motivo == "Prazo de entrega":
            frase += f" Prazo de entrega também é o <b>principal motivo de perda</b> de negócios no CRM ({perda_prazo} oportunidades)."
        b.append(frase)
    else:
        b.append(f"{pct(R['no_prazo_geral'])} dos pedidos faturados saíram no prazo prometido.")
    if R["top10_part"] >= 50:
        b.append(f"A receita está concentrada: os <b>10 maiores clientes</b> somam <b>{pct(R['top10_part'])}</b> do faturamento, "
                 f"e o maior sozinho responde por {pct(R['maior_cliente'][3])}.")
    b.append(f"A carteira de pedidos a faturar está em <b>{mi(R['carteira'])}</b> ({R['carteira_qtd']} pedidos), "
             f"e há {mi(R['pipeline'])} em propostas e negociações ativas no CRM ({R['pipeline_qtd']} oportunidades).")
    if R["sem_pecas"] or R["parados"]:
        b.append(f"No pós-venda, <b>{len(R['sem_pecas'])} clientes</b> com máquinas nossas nunca compraram peças de reposição, "
                 f"e {len(R['parados'])} clientes não compram há mais de 12 meses.")
    T["resumo"] = b

    # faturamento
    melhor = max(R["mensal"], key=lambda m: m[1])
    T["faturamento"] = (
        f"Em {MESES_LONGO[R['mes'] - 1]} o faturamento foi de {mi(R['fat_mes'])}"
        + (f", contra {mi(R['fat_mes_ant'])} no mesmo mês de {R['ano'] - 1} ({var(variacao(R['fat_mes'], R['fat_mes_ant']))})"
           if R["fat_mes_ant"] else "")
        + f". No acumulado, o melhor mês foi {MESES_LONGO[melhor[0] - 1]} ({mi(melhor[1])}). "
        "O faturamento mês a mês oscila muito porque uma única fábrica completa pode valer mais que um mês inteiro "
        "de peças e equipamentos. Por isso a comparação mais justa é a do acumulado no ano.")
    partes = [f"{l['linha'].lower()} ({pct(l['part'])}, {var(l['var'])})" for l in R["linhas"]]
    marg = sorted([l for l in R["linhas"] if l["margem"] is not None], key=lambda l: -l["margem"])
    T["linhas"] = (
        f"Por linha de produto, a receita se divide em {partes[0]}, {partes[1]} e {partes[2]}. "
        + (f"A margem bruta estimada é maior em {marg[0]['linha'].lower()} ({pct(marg[0]['margem'])}) "
           f"e menor em {marg[-1]['linha'].lower()} ({pct(marg[-1]['margem'])}). "
           "Crescer em peças, que é venda recorrente para a base já instalada, protege a margem e suaviza o caixa." if marg else ""))

    # prazos e carteira
    pz = "; ".join(f"{p['linha'].lower()}: {pct(p['no_prazo'])} no prazo"
                   + (f", atraso médio de {p['atraso_medio']:.0f} dias nos atrasados" if p["atrasados"] else "")
                   for p in R["prazo"] if p["pedidos"])
    T["prazo"] = (f"Dos pedidos faturados no período, {pct(R['no_prazo_geral'])} saíram até a data prometida ({pz}). "
                  + (f"O atraso pesa nas vendas: “prazo de entrega” aparece em {perda_prazo} das "
                     f"{sum(c for _, c in R['motivos'])} oportunidades perdidas, "
                     + ("à frente de qualquer outro motivo. " if top_motivo == "Prazo de entrega" else "entre os principais motivos. ")
                     if perda_prazo else ""))
    cm = ", ".join(f"{MESES[int(m[5:7]) - 1]}/{m[2:4]}: {mi(v)}" for m, v in R["carteira_meses"])
    T["carteira"] = (f"A carteira a faturar soma {mi(R['carteira'])}, sendo {mi(R['carteira_linha']['Fábricas completas'])} "
                     f"em fábricas completas. Pela data de entrega prometida, ela se distribui assim: {cm}."
                     + (f" No período foram cancelados {R['cancelados']['qtd']} pedidos, somando {mi(R['cancelados']['valor'])}."
                        if R["cancelados"]["qtd"] else ""))

    # vendedores
    vs = [v for v in R["vendedores"] if v["fat"]]
    top_v = max(vs, key=lambda v: v["fat"])
    cres_v = max((v for v in vs if v["var"] is not None), key=lambda v: v["var"], default=None)
    desc_v = max(vs, key=lambda v: v["desconto"])
    conv = [v for v in vs if v["conversao"] is not None]
    T["vendedores"] = (
        f"{top_v['nome'].split()[0]} ({top_v['regiao']}) lidera com {mi(top_v['fat'])}, {pct(top_v['fat'] / R['fat'] * 100)} do total. "
        + (f"O maior crescimento foi de {cres_v['nome'].split()[0]} ({var(cres_v['var'])}). " if cres_v and cres_v is not top_v else "")
        + f"O desconto médio concedido foi de {pct(R['desconto_medio'], 1)} sobre o preço de tabela ({mi(R['desconto_total'])} no período)"
        + (f"; o mais alto é o de {desc_v['nome'].split()[0]}, com {pct(desc_v['desconto'], 1)}."
           if desc_v["desconto"] > R["desconto_medio"] + .5 else ".")
        + (f" Na conversão de oportunidades do CRM, a taxa vai de {pct(min(v['conversao'] for v in conv))} a "
           f"{pct(max(v['conversao'] for v in conv))} entre os vendedores." if len(conv) > 1 else ""))
    T["desc_v"] = desc_v

    # clientes e regiões
    mg = next((x for x in R["ufs"] if x[0] == "MG"), None)
    fora = [x for x in R["ufs"] if x[0] != "MG"]
    cres_uf = max((x for x in fora if x[3] is not None and x[2] > 50000), key=lambda x: x[3], default=None)
    T["clientes"] = (
        f"{R['clientes_ativos']} clientes compraram no período, {R['clientes_novos']} deles pela primeira vez. "
        f"Os 10 maiores concentram {pct(R['top10_part'])} da receita. "
        + ("É um nível alto: a perda de um ou dois desses clientes muda o resultado do ano. " if R["top10_part"] >= 50 else "")
        + (f"Minas Gerais responde por {pct(mg[4])} do faturamento" if mg else "")
        + (f"; fora de Minas, o destaque de crescimento é {cres_uf[0]} ({var(cres_uf[3])})." if cres_uf else "."))
    T["posvenda"] = (
        f"Há {len(R['sem_pecas'])} clientes no Brasil que compraram fábricas ou equipamentos e nunca compraram peças de reposição. "
        "Martelos, peneiras, correias e canecas se desgastam com o uso, então essas peças provavelmente estão sendo compradas "
        "de concorrentes ou de fabricantes genéricos. "
        + (f"Além disso, {len(R['parados'])} clientes que já compraram não fazem pedido há mais de 12 meses "
           f"(os maiores estão na tabela abaixo)." if R["parados"] else ""))

    # funil
    melhor_o = next((o for o in R["origens"] if o[2] + o[3] >= 15), R["origens"][0])
    pior_o = next((o for o in reversed(R["origens"]) if o[2] + o[3] >= 15 and o[4] is not None), R["origens"][-1])
    T["funil"] = (
        f"Entraram {R['leads_qtd']} oportunidades no CRM no período. Das que já foram decididas, "
        f"{pct(R['conversao_geral'])} viraram venda. Por origem, a melhor conversão é a de "
        f"<b>{melhor_o[0].lower()}</b> ({pct(melhor_o[4])}), e a pior é a de {pior_o[0].lower()} ({pct(pior_o[4])}). "
        f"Os motivos de perda mais citados são {', '.join(m.lower() for m, _ in R['motivos'][:3])}. "
        f"Estão em andamento {R['pipeline_qtd']} propostas e negociações com contato nos últimos 90 dias ({mi(R['pipeline'])})"
        + (f"; outras {R['esquecidos']} ({mi(R['esquecidos_valor'])}) estão marcadas como abertas, mas sem contato há mais de "
           "90 dias. Na prática estão perdidas ou esquecidas, e deixam o funil maior do que ele é." if R["esquecidos"] else "."))
    T["melhor_o"], T["pior_o"] = melhor_o, pior_o

    # recomendações
    rec = []
    if R["no_prazo_geral"] < 80:
        rec.append(("Atacar o prazo de entrega antes de buscar mais vendas",
                    f"Com {pct(R['no_prazo_geral'])} dos pedidos no prazo e o prazo como "
                    f"{'principal ' if top_motivo == 'Prazo de entrega' else ''}motivo de perda, cada semana de atraso custa "
                    "vendas novas. Sugestão: revisar com o PCP os prazos prometidos na proposta (prometer o que a fábrica "
                    "consegue cumprir) e acompanhar semanalmente os pedidos de fábrica completa em produção."))
    if R["sem_pecas"]:
        rec.append(("Programa de peças para a base instalada",
                    f"Contatar os {len(R['sem_pecas'])} clientes com máquinas nossas que nunca compraram peças, oferecendo "
                    "kit de manutenção preventiva (martelos, peneiras, correias, canecas) e revisão técnica. É venda "
                    "recorrente, de margem boa e sem custo de prospecção."))
    if R["top10_part"] >= 50:
        rec.append(("Reduzir a dependência dos maiores clientes",
                    f"Com {pct(R['top10_part'])} da receita em 10 clientes, vale acompanhar esses contratos de perto "
                    "(visita, pós-venda, condição de pagamento) e direcionar a prospecção para as regiões onde já há crescimento"
                    + (f", como {cres_uf[0]}" if cres_uf else "") + "."))
    if melhor_o and pior_o and melhor_o[4] - pior_o[4] >= 10:
        rec.append((f"Dar prioridade a {melhor_o[0].lower()}",
                    f"Oportunidades vindas de {melhor_o[0].lower()} convertem {pct(melhor_o[4])}, contra {pct(pior_o[4])} "
                    f"de {pior_o[0].lower()}. Vale garantir resposta rápida nesse canal e rever o esforço em {pior_o[0].lower()}."))
    if desc_v["desconto"] > R["desconto_medio"] + .5:
        rec.append(("Alinhar a política de desconto",
                    f"O desconto médio de {desc_v['nome'].split()[0]} ({pct(desc_v['desconto'], 1)}) está acima da média da equipe "
                    f"({pct(R['desconto_medio'], 1)}). Pode ser justificado pelo perfil de grandes contas, mas convém definir "
                    "faixas de desconto com aprovação da diretoria acima de um limite."))
    if R["esquecidos"] >= 5:
        rec.append(("Limpar o funil do CRM",
                    f"{R['esquecidos']} oportunidades estão abertas sem contato há mais de 90 dias ({mi(R['esquecidos_valor'])}). "
                    "Cada vendedor deve retomar o contato ou encerrar como perdida, registrando o motivo. "
                    "Sem isso, a previsão de vendas fica inflada."))
    if R["cancelados"]["valor"] > .05 * R["fat"]:
        rec.append(("Entender os cancelamentos",
                    f"Os pedidos cancelados ({mi(R['cancelados']['valor'])}) equivalem a "
                    f"{pct(R['cancelados']['valor'] / R['fat'] * 100)} do faturamento. Registrar o motivo de cada "
                    "cancelamento no sistema para saber se é crédito, prazo ou desistência."))
    T["recomendacoes"] = rec
    return T


# --------------------------------------------------------------------------- #
# gráficos em SVG
# --------------------------------------------------------------------------- #
def _topo_redondo(x, y, w, h, r=4):
    r = min(r, h, w / 2)
    if h <= 0:
        return ""
    return (f"M{x:.1f},{y + h:.1f}V{y + r:.1f}Q{x:.1f},{y:.1f} {x + r:.1f},{y:.1f}H{x + w - r:.1f}"
            f"Q{x + w:.1f},{y:.1f} {x + w:.1f},{y + r:.1f}V{y + h:.1f}Z")


def _direita_redonda(x, y, w, h, r=4):
    r = min(r, w, h / 2)
    if w <= 0:
        return ""
    return (f"M{x:.1f},{y:.1f}H{x + w - r:.1f}Q{x + w:.1f},{y:.1f} {x + w:.1f},{y + r:.1f}V{y + h - r:.1f}"
            f"Q{x + w:.1f},{y + h:.1f} {x + w - r:.1f},{y + h:.1f}H{x:.1f}Z")


def _escala(maximo):
    passos = [1, 2, 2.5, 5, 10]
    bruto = maximo / 4
    mag = 10 ** len(str(int(bruto))) / 10 if bruto >= 1 else 1
    passo = next(p * mag for p in passos if p * mag >= bruto)
    return passo, passo * 4


def grafico_mensal(R):
    W, H, L, B, T = 720, 280, 62, 34, 16
    _, topo = _escala(max(max(a, b) for _, a, b in R["mensal"]) or 1)
    passo = topo / 4
    n = len(R["mensal"])
    larg = (W - L - 8) / n
    bw = min(22, (larg - 10) / 2)
    y = lambda v: T + (H - T - B) * (1 - v / topo)
    s = [f'<svg viewBox="0 0 {W} {H}" class="grafico" role="img" aria-label="Faturamento mensal {R["ano"]} e {R["ano"] - 1}">']
    for k in range(5):
        v = passo * k
        s.append(f'<line x1="{L}" x2="{W - 8}" y1="{y(v):.1f}" y2="{y(v):.1f}" class="grade"/>')
        s.append(f'<text x="{L - 8}" y="{y(v) + 4:.1f}" class="eixo" text-anchor="end">{mi(v).replace("R$ ", "") if v else "0"}</text>')
    for i, (m, a, b) in enumerate(R["mensal"]):
        cx = L + larg * i + larg / 2
        for k, (v, cls, ano) in enumerate(((b, "s2", R["ano"] - 1), (a, "s1", R["ano"]))):
            x = cx - bw - 1 + k * (bw + 2)
            s.append(f'<g class="marca"><title>{MESES[m - 1]}/{ano}: {brl(v)}</title>'
                     f'<rect x="{x - 1:.1f}" y="{T}" width="{bw + 2:.1f}" height="{H - T - B}" class="alvo"/>'
                     f'<path d="{_topo_redondo(x, y(v), bw, y(0) - y(v))}" class="{cls}"/></g>')
        s.append(f'<text x="{cx:.1f}" y="{H - B + 18}" class="eixo" text-anchor="middle">{MESES[m - 1]}</text>')
    s.append(f'<line x1="{L}" x2="{W - 8}" y1="{y(0):.1f}" y2="{y(0):.1f}" class="base"/></svg>')
    return "".join(s)


def grafico_barras(itens, fmt, rotulo_larg=190, maximo=None, altura_barra=22):
    """itens: (rótulo, valor, texto opcional à direita)."""
    W, gap = 720, 12
    H = len(itens) * (altura_barra + gap) + 4
    maximo = maximo or max(v for _, v, *_ in itens) or 1
    area = W - rotulo_larg - 110
    s = [f'<svg viewBox="0 0 {W} {H}" class="grafico" role="img">']
    for i, (rot, v, *extra) in enumerate(itens):
        y0 = i * (altura_barra + gap) + 2
        w = area * v / maximo
        texto = extra[0] if extra else fmt(v)
        s.append(f'<g class="marca"><title>{e(rot)}: {e(texto)}</title>'
                 f'<rect x="0" y="{y0 - 4}" width="{W}" height="{altura_barra + 8}" class="alvo"/>'
                 f'<text x="{rotulo_larg - 12}" y="{y0 + altura_barra / 2 + 5:.1f}" class="rot" text-anchor="end">{e(rot)}</text>'
                 f'<path d="{_direita_redonda(rotulo_larg, y0, w, altura_barra)}" class="s1"/>'
                 f'<text x="{rotulo_larg + w + 8:.1f}" y="{y0 + altura_barra / 2 + 5:.1f}" class="val">{e(texto)}</text></g>')
    s.append(f'<line x1="{rotulo_larg}" x2="{rotulo_larg}" y1="0" y2="{H}" class="base"/></svg>')
    return "".join(s)


# --------------------------------------------------------------------------- #
# HTML
# --------------------------------------------------------------------------- #
def tabela(cab, linhas, num_cols=()):
    th = "".join(f'<th class="{"n" if i in num_cols else ""}">{c}</th>' for i, c in enumerate(cab))
    tr = "".join("<tr>" + "".join(f'<td class="{"n" if i in num_cols else ""}">{c}</td>' for i, c in enumerate(l)) + "</tr>"
                 for l in linhas)
    return f'<div class="tab"><table><thead><tr>{th}</tr></thead><tbody>{tr}</tbody></table></div>'


LOGO = AQUI.parents[1] / "base-de-dados" / "logo_metalurgica_modelo.svg"


def logo_inline():
    svg = LOGO.read_text(encoding="utf-8")
    return svg.replace("<svg ", '<svg class="logo" ', 1)


def montar_html(R, T, pdf=False):
    ref_txt = f"{MESES_LONGO[R['mes'] - 1]} de {R['ano']}"
    k = [("Faturamento no ano", mi_curto(R["fat"]), f"{var(R['var'])} sobre {R['ano'] - 1}" if R["var"] is not None else ""),
         ("Carteira a faturar", mi_curto(R["carteira"]), f"{R['carteira_qtd']} pedidos"),
         ("Pedidos no prazo", pct(R["no_prazo_geral"]), "dos faturados no período"),
         ("10 maiores clientes", pct(R["top10_part"]), "do faturamento")]
    numeros = "".join(f'<div class="num"><div class="r">{a}</div><div class="v">{b}</div><div class="s">{c}</div></div>' for a, b, c in k)
    resumo = "".join(f"<li>{x}</li>" for x in T["resumo"])

    mensal_tab = tabela(["Mês", str(R["ano"] - 1), str(R["ano"]), "Variação"],
                        [[MESES[m - 1], brl(b, 0), brl(a, 0), var(variacao(a, b))] for m, a, b in R["mensal"]]
                        + [["<b>Acumulado</b>", f"<b>{brl(R['fat_ant'], 0)}</b>", f"<b>{brl(R['fat'], 0)}</b>", f"<b>{var(R['var'])}</b>"]],
                        (1, 2, 3))
    linhas_tab = tabela(["Linha", f"{R['ano'] - 1}", f"{R['ano']}", "Variação", "Participação", "Pedidos", "Ticket médio", "Margem bruta est."],
                        [[l["linha"], mi(l["fat_ant"]), mi(l["fat"]), var(l["var"]), pct(l["part"]), l["pedidos"], mi(l["ticket"]),
                          pct(l["margem"]) if l["margem"] is not None else "—"] for l in R["linhas"]], (1, 2, 3, 4, 5, 6, 7))
    prazo_g = grafico_barras([(p["linha"], p["no_prazo"] or 0,
                               f"{pct(p['no_prazo'] or 0)} no prazo · {p['pedidos']} pedidos") for p in R["prazo"] if p["pedidos"]],
                             pct, maximo=100)
    vend_tab = tabela(["Vendedor", "Região", "Faturamento", f"vs {R['ano'] - 1}", "Pedidos", "Ticket médio", "Desconto médio", "Conversão CRM"],
                      [[v["nome"], v["regiao"], mi(v["fat"]), var(v["var"]) if v["var"] is not None else "base pequena", v["pedidos"], mi(v["ticket"]), pct(v["desconto"], 1),
                        pct(v["conversao"]) if v["conversao"] is not None else "sem CRM"] for v in R["vendedores"]], (2, 3, 4, 5, 6, 7))
    top_tab = tabela(["Cliente", "UF", "Faturamento", "Participação"],
                     [[e(c), u, mi(v), pct(p, 1)] for c, u, v, p in R["top10"]], (2, 3))
    uf_g = grafico_barras([(u, v, f"{mi(v)} · {pct(p)}") for u, v, _, _, p in R["ufs"]], mi, rotulo_larg=120)
    parados_tab = tabela(["Cliente", "UF", "Última compra", "Comprou no total"],
                         [[e(c), u, d.strftime("%d/%m/%Y"), mi(t)] for c, u, d, t in R["parados"][:8]], (3,))
    orig_g = grafico_barras([(o, c or 0, f"{pct(c or 0)} · {g} de {g + p}") for o, t, g, p, c in R["origens"]], pct,
                            maximo=100, rotulo_larg=170)
    mot_g = grafico_barras([(m, c, str(c)) for m, c in R["motivos"]], str, rotulo_larg=230)
    recs = "".join(f"<li><h3>{e(t)}</h3><p>{e(x)}</p></li>" for t, x in T["recomendacoes"])
    details = "<details open>" if pdf else "<details>"

    return f"""<title>Relatório Comercial {MESES[R['mes'] - 1].capitalize()}/{R['ano']}</title>
<meta name="claude:viewport-fit-sides" content="cover">
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500&family=IBM+Plex+Sans:wght@400;500;600;700&display=swap">
<style>
/* Layout: documento branco em coluna de leitura, cabeçalho com a logo; números-chave logo abaixo do título; pronto para A4.
   Visual único e claro de propósito (papel branco), por isso sem tema escuro. */
:root {{ color-scheme:light; --bg:#ffffff; --surface:#ffffff; --ink:#151b17; --muted:#5f6a63; --line:#e3e8e3; --brand:#1f5130;
  --s1:#2a8550; --s2:#257de0; --grid:#edf1ed; --hl:#f2f7f3;
  --sans:"IBM Plex Sans","Segoe UI",system-ui,Arial,sans-serif; --mono:"IBM Plex Mono",Consolas,monospace; }}
* {{ box-sizing:border-box; }}
html {{ -webkit-print-color-adjust:exact; print-color-adjust:exact; }}
body {{ background:var(--bg); color:var(--ink); font:15.5px/1.65 var(--sans); margin:0; }}
.doc {{ max-width:860px; margin:0 auto; padding-block:32px 56px; padding-left:max(16px, env(safe-area-inset-left, 0px));
  padding-right:max(16px, env(safe-area-inset-right, 0px)); }}
h1, h2, h3 {{ font-family:var(--sans); text-wrap:balance; margin:0; }}
h1 {{ font-size:clamp(28px, 4.2vw, 38px); font-weight:700; line-height:1.15; letter-spacing:-.02em; }}
h2 {{ font-size:21px; font-weight:700; letter-spacing:-.01em; margin:44px 0 12px; padding-top:18px; border-top:1px solid var(--line); }}
h3 {{ font-size:16px; font-weight:600; }}
p {{ margin:0 0 14px; max-width:68ch; }}
.cabecalho {{ display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:12px 24px;
  padding-bottom:18px; margin-bottom:28px; border-bottom:3px solid var(--brand); }}
.logo {{ height:46px; width:auto; display:block; }}
.cabecalho .tag {{ font-size:12px; letter-spacing:.12em; text-transform:uppercase; color:var(--muted); font-weight:600; text-align:right; }}
.memo {{ display:grid; grid-template-columns:auto 1fr; gap:2px 16px; font-size:14px; color:var(--muted); margin:18px 0 0;
  padding:12px 0; border-block:1px solid var(--line); }}
.memo dt {{ font-weight:600; color:var(--ink); }} .memo dd {{ margin:0; }}
.eyebrow {{ font-size:12px; letter-spacing:.14em; text-transform:uppercase; color:var(--s1); font-weight:600; margin-bottom:6px; }}
.nums {{ display:grid; grid-template-columns:repeat(4, minmax(0, 1fr)); gap:12px; margin:26px 0; }}
.num {{ background:var(--hl); padding:14px 16px; min-width:0; border-radius:10px; border-top:3px solid var(--brand); }}
.num .r {{ font-size:12px; color:var(--muted); }}
.num .v {{ font-family:var(--sans); font-size:clamp(20px, 2.6vw, 26px); font-weight:700; white-space:nowrap; letter-spacing:-.01em;
  font-variant-numeric:tabular-nums; color:var(--brand); }}
.num .s {{ font-size:12px; color:var(--muted); }}
.resumo {{ border-left:3px solid var(--s1); padding:4px 0 4px 34px; margin:0; display:grid; gap:8px; }}
.resumo li {{ max-width:70ch; }}
.fig {{ background:var(--surface); border:1px solid var(--line); border-radius:10px; padding:16px 18px; margin:18px 0 22px; }}
.fig figcaption {{ font-weight:600; font-size:14px; margin-bottom:10px; display:flex; flex-wrap:wrap; gap:6px 18px; align-items:center; }}
.leg {{ display:inline-flex; gap:6px; align-items:center; font-weight:400; color:var(--muted); font-size:13px; }}
.leg i {{ width:12px; height:12px; border-radius:3px; display:inline-block; }}
.grafico {{ width:100%; height:auto; display:block; overflow:visible; }}
.grafico .s1 {{ fill:var(--s1); }} .grafico .s2 {{ fill:var(--s2); }}
.grafico .grade {{ stroke:var(--grid); stroke-width:1; }} .grafico .base {{ stroke:var(--muted); stroke-width:1; }}
.grafico .eixo {{ fill:var(--muted); font:12px var(--mono); }} .grafico .rot {{ fill:var(--ink); font:14px var(--sans); }}
.grafico .val {{ fill:var(--muted); font:13px var(--mono); }}
.grafico .alvo {{ fill:transparent; }} .grafico .marca:hover .alvo {{ fill:var(--grid); }}
details {{ margin-top:10px; font-size:14px; }} summary {{ cursor:pointer; color:var(--brand); font-weight:500; }}
.tab {{ overflow-x:auto; margin:12px 0 20px; }}
table {{ border-collapse:collapse; width:100%; font-size:14px; }}
th {{ text-align:left; font-size:12px; color:var(--muted); font-weight:600; padding:8px 10px; border-bottom:1px solid var(--line); white-space:nowrap; }}
td {{ padding:8px 10px; border-bottom:1px solid var(--line); }}
.n {{ text-align:right; font-family:var(--mono); font-variant-numeric:tabular-nums; white-space:nowrap; }}
.recs {{ list-style:none; padding:0; margin:0; counter-reset:r; display:grid; gap:14px; }}
.recs li {{ counter-increment:r; display:grid; grid-template-columns:36px 1fr; column-gap:12px; background:var(--surface);
  border:1px solid var(--line); border-radius:10px; padding:16px 18px; }}
.recs li::before {{ content:counter(r); grid-row:span 2; font:700 22px var(--sans); color:var(--s1); }}
.recs p {{ margin:4px 0 0; color:var(--muted); }}
.nota {{ font-size:13px; color:var(--muted); margin-top:36px; border-top:1px solid var(--line); padding-top:14px; }}
@page {{ size:A4; margin:14mm 14mm 16mm; }}
@media print {{
  body {{ font-size:10.5pt; line-height:1.55; }}
  .doc {{ max-width:none; padding:0; }}
  h2 {{ break-after:avoid; margin-top:26px; }} h3 {{ break-after:avoid; }}
  .fig, .recs li, .nums, tr, .resumo li {{ break-inside:avoid; }}
  summary {{ list-style:none; color:var(--ink); font-weight:600; }} summary::-webkit-details-marker {{ display:none; }}
  .grafico .marca:hover .alvo {{ fill:transparent; }}
  .nums {{ grid-template-columns:repeat(4, minmax(0, 1fr)); }}
}}
@media screen and (max-width:640px) {{ .nums {{ grid-template-columns:repeat(2, minmax(0, 1fr)); }} body {{ font-size:15px; }}
  .grafico .rot {{ font-size:17px; }} .grafico .val, .grafico .eixo {{ font-size:15px; }} }}
</style>
<article class="doc">
  <header class="cabecalho">{logo_inline()}<div class="tag">Relatório comercial<br>{MESES[R['mes'] - 1]}/{R['ano']}</div></header>
  <div class="eyebrow">Acumulado do ano</div>
  <h1>Resultado comercial de {T['periodo']}</h1>
  <dl class="memo"><dt>Para</dt><dd>Diretoria</dd><dt>De</dt><dd>Administrativo comercial</dd>
    <dt>Referência</dt><dd>{ref_txt}, acumulado no ano, comparado com {T['periodo_ant']}</dd></dl>
  <section class="nums" aria-label="Números-chave">{numeros}</section>
  <h2 style="border:0;margin-top:8px;padding-top:0">Resumo</h2>
  <ul class="resumo">{resumo}</ul>

  <h2>Faturamento</h2>
  <p>{T['faturamento']}</p>
  <figure class="fig"><figcaption>Faturamento por mês
    <span class="leg"><i style="background:var(--s2)"></i>{R['ano'] - 1}</span><span class="leg"><i style="background:var(--s1)"></i>{R['ano']}</span></figcaption>
    {grafico_mensal(R)}{details}<summary>Números do gráfico</summary>{mensal_tab}</details></figure>
  <p>{T['linhas']}</p>
  {linhas_tab}

  <h2>Prazo de entrega e carteira</h2>
  <p>{T['prazo']}</p>
  <figure class="fig"><figcaption>Pedidos faturados até a data prometida, por linha</figcaption>{prazo_g}</figure>
  <p>{T['carteira']}</p>

  <h2>Vendedores</h2>
  <p>{T['vendedores']}</p>
  {vend_tab}

  <h2>Clientes e regiões</h2>
  <p>{T['clientes']}</p>
  <figure class="fig"><figcaption>Faturamento por estado</figcaption>{uf_g}</figure>
  {details}<summary>Os 10 maiores clientes</summary>{top_tab}</details>
  <h3 style="margin-top:26px">Pós-venda: peças para a base instalada</h3>
  <p>{T['posvenda']}</p>
  {parados_tab if R['parados'] else ''}

  <h2>Funil de vendas</h2>
  <p>{T['funil']}</p>
  <figure class="fig"><figcaption>Conversão por origem da oportunidade (ganhas sobre decididas)</figcaption>{orig_g}</figure>
  <figure class="fig"><figcaption>Motivos de perda</figcaption>{mot_g}</figure>

  <h2>Recomendações</h2>
  <ol class="recs">{recs}</ol>

  <p class="nota">Como os números foram calculados. Faturamento = notas fiscais de venda emitidas no período. A comparação é sempre
  com o mesmo intervalo de datas do ano anterior. Margem bruta estimada pelo custo padrão dos produtos (materiais e mão de obra),
  sem despesas comerciais e impostos. "No prazo" = faturado até a data de entrega prometida no pedido. Conversão = oportunidades
  ganhas sobre ganhas e perdidas, sem contar as ainda em aberto. Dados fictícios da Metalúrgica Modelo Ltda.; relatório escrito
  automaticamente por <span style="font-family:var(--mono)">gerar_relatorio.py</span> em {dt.datetime.now():%d/%m/%Y %H:%M}.</p>
</article>
"""


def gerar_excel(destino, R):
    wb = Workbook()
    wb.remove(wb.active)
    abas = {
        "Mensal": (["Mês", f"Faturamento {R['ano'] - 1}", f"Faturamento {R['ano']}"],
                   [[MESES[m - 1], b, a] for m, a, b in R["mensal"]]),
        "Linhas": (["Linha", "Ano anterior", "Ano atual", "Variação %", "Participação %", "Pedidos", "Ticket médio", "Margem bruta est. %"],
                   [[l["linha"], l["fat_ant"], l["fat"], l["var"], l["part"], l["pedidos"], l["ticket"], l["margem"]] for l in R["linhas"]]),
        "Prazo": (["Linha", "Pedidos faturados", "% no prazo", "Atrasados", "Atraso médio (dias)"],
                  [[p["linha"], p["pedidos"], p["no_prazo"], p["atrasados"], p["atraso_medio"]] for p in R["prazo"]]),
        "Vendedores": (["Vendedor", "Região", "Faturamento", "Ano anterior", "Variação %", "Pedidos", "Ticket médio", "Desconto %",
                        "Desconto R$", "Leads", "Conversão %"],
                       [[v["nome"], v["regiao"], v["fat"], v["fat_ant"], v["var"], v["pedidos"], v["ticket"], v["desconto"],
                         v["desconto_valor"], v["leads"], v["conversao"]] for v in R["vendedores"]]),
        "Estados": (["UF", "Faturamento", "Ano anterior", "Variação %", "Participação %"], [list(x) for x in R["ufs"]]),
        "Top 10 clientes": (["Cliente", "UF", "Faturamento", "Participação %"], [list(x) for x in R["top10"]]),
        "Clientes parados": (["Cliente", "UF", "Última compra", "Total comprado"], [list(x) for x in R["parados"]]),
        "Funil por origem": (["Origem", "Oportunidades", "Ganhas", "Perdidas", "Conversão %"], [list(x) for x in R["origens"]]),
        "Motivos de perda": (["Motivo", "Quantidade"], [list(x) for x in R["motivos"]]),
    }
    for nome, (cab, linhas) in abas.items():
        ws = wb.create_sheet(nome)
        ws.append(cab)
        for l in linhas:
            ws.append([round(x, 2) if isinstance(x, float) else x for x in l])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F5130")
        for i, c in enumerate(cab, 1):
            ws.column_dimensions[get_column_letter(i)].width = max(14, min(45, len(c) + 4))
        ws.freeze_panes = "A2"
    wb.save(destino)


NAVEGADORES = [Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
               Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
               Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")]


def gerar_pdf(R, T, destino):
    """Imprime o relatório em PDF A4 com o Edge ou o Chrome em modo invisível (headless)."""
    navegador = next((n for n in NAVEGADORES if n.exists()), None)
    if not navegador:
        print("Edge ou Chrome não encontrado: PDF não gerado.")
        return None
    # página completa (com charset) só para a impressão; é apagada no fim
    temp = destino.with_suffix(".impressao.html")
    temp.write_text('<!doctype html><html lang="pt-BR"><head><meta charset="utf-8">'
                    + montar_html(R, T, pdf=True) + "</html>", encoding="utf-8")
    with tempfile.TemporaryDirectory() as perfil:
        subprocess.run([str(navegador), "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                        f"--user-data-dir={perfil}", "--virtual-time-budget=8000", "--run-all-compositor-stages-before-draw",
                        f"--print-to-pdf={destino}", temp.resolve().as_uri()],
                       check=True, capture_output=True, timeout=120)
    temp.unlink()
    return destino if destino.exists() else None


def main():
    ap = argparse.ArgumentParser(description="Gera o relatório comercial para a diretoria.")
    ap.add_argument("--mes", default="2026-11", help="mês de referência AAAA-MM (acumulado do ano até ele)")
    ap.add_argument("--saida", type=Path, default=AQUI / "saida")
    args = ap.parse_args()
    R = analisar(args.mes)
    T = escrever(R)
    args.saida.mkdir(parents=True, exist_ok=True)
    pagina = args.saida / f"relatorio_comercial_{args.mes}.html"
    # página completa: abre direto no navegador ou no GitHub Pages, com acentos e celular certos
    pagina.write_text('<!doctype html>\n<html lang="pt-BR">\n<meta charset="utf-8">\n'
                      '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
                      + montar_html(R, T), encoding="utf-8")
    gerar_excel(args.saida / f"relatorio_comercial_{args.mes}.xlsx", R)
    pdf = gerar_pdf(R, T, args.saida / f"relatorio_comercial_{args.mes}.pdf")
    print(f"Relatório de {T['periodo']}: {pagina}")
    if pdf:
        print(f"PDF: {pdf}")
    for b in T["resumo"]:
        print(" -", html.unescape(b.replace("<b>", "").replace("</b>", "")))
    print(f"Recomendações: {len(T['recomendacoes'])}")


if __name__ == "__main__":
    main()
