#!/usr/bin/env python3
"""
Contas a pagar com conciliação bancária.

1. Confere se os títulos liberados na conferência de NF-e (projeto 1) já estão no contas a pagar.
2. Concilia o extrato do banco com os títulos pagos e recebidos: cada lançamento do
   extrato é casado com o título certo pelo valor, pela data e pelo nome que o banco
   escreve no histórico (truncado e sem acento), ou pelo nosso número do boleto.
3. Levanta as pendências: lançamento sem título, pagamento em duplicidade, título
   vencido sem pagamento, crédito ainda não compensado e encargos bancários a lançar.
4. Monta a agenda de pagamentos dos próximos dias.

Saídas em ./saida:
    conciliacao_<data>.xlsx     planilha com Resumo, Pendências, Agenda e Extrato conciliado
    painel.html                 painel visual, abre em qualquer navegador
    encargos_a_lancar.csv       tarifas, juros e IOF para lançar como despesa bancária

Uso:
    python conciliar.py                         -> extrato completo da base (jan/2025 a nov/2026)
    python conciliar.py --ofx extrato.ofx       -> um extrato OFX exportado do banco
"""
import argparse
import csv
import datetime as dt
import json
import re
import sqlite3
import time
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parents[1] / "base-de-dados" / "dados"
TITULOS_PROJETO_1 = AQUI.parent / "01-conferencia-nfe" / "saida" / "titulos_a_lancar.csv"
HOJE_PADRAO = "2026-12-02"   # "hoje" da base fictícia

# palavras que o banco acrescenta ao histórico e não ajudam a identificar ninguém
PALAVRAS_BANCO = {"PAG", "BOLETO", "PIX", "ENV", "REC", "TED", "LIQ", "COBRANCA", "CRED", "DEB", "GUIA", "SOBRE"}
# palavras que não identificam a empresa
PALAVRAS_NOME = {"LTDA", "SA", "S", "A", "DE", "DA", "DO", "DOS", "DAS", "E", "ME", "EIRELI", "FICTICIA", "SRL"}
# como cada tipo de título aparece no histórico do banco
APELIDOS = {
    "Salários": "FOLHA SALARIOS", "FGTS": "FGTS", "ICMS": "DAE ICMS MG", "INSS": "DARF", "PIS/COFINS": "DARF",
    "IRPJ/CSLL": "DARF", "Empréstimos e financiamentos": "PARCELA EMPRESTIMO",
    "Distribuição de lucros": "DISTRIBUICAO LUCROS",
    "Banco repassador (FINAME)": "BANCO REPASSADOR FINAME", "Banco emissor do Cartão BNDES": "CARTAO BNDES",
}
ENCARGO = re.compile(r"^(TARIFA|JUROS|IOF)")
OPERACAO_BANCARIA = re.compile(r"^CRED EMPRESTIMO")


def sem_acento(s):
    return unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode()


def palavras(s, descartar=PALAVRAS_NOME):
    return [p for p in re.sub(r"[^A-Z0-9]+", " ", sem_acento(s).upper()).split() if p not in descartar]


def centavos(v):
    return int(round(v * 100))


def data(s):
    return dt.date.fromisoformat(s) if isinstance(s, str) else s


# --------------------------------------------------------------------------- #
# leitura
# --------------------------------------------------------------------------- #
def ler_extrato_base(con):
    linhas = con.execute("select data, historico, documento, valor, saldo from extrato_bancario order by rowid").fetchall()
    saldo_ini = linhas[0][4]
    ext = [{"id": f"E{i:05d}", "data": data(d), "historico": h, "documento": doc, "valor": v}
           for i, (d, h, doc, v, _) in enumerate(linhas[1:], 1)]
    return ext, saldo_ini, linhas[-1][4]


def ler_ofx(caminho):
    txt = Path(caminho).read_text(encoding="cp1252", errors="replace")

    def campo(bloco, tag):
        m = re.search(rf"<{tag}>([^<\r\n]*)", bloco)
        return m.group(1).strip() if m else None

    ext = []
    for i, bloco in enumerate(re.findall(r"<STMTTRN>(.*?)</STMTTRN>", txt, re.S), 1):
        d = campo(bloco, "DTPOSTED")[:8]
        ext.append({"id": f"E{i:05d}", "data": dt.date(int(d[:4]), int(d[4:6]), int(d[6:])),
                    "historico": campo(bloco, "MEMO"), "documento": campo(bloco, "CHECKNUM"),
                    "valor": float(campo(bloco, "TRNAMT"))})
    saldo_fim = float(campo(txt, "BALAMT") or 0)
    return ext, saldo_fim - sum(e["valor"] for e in ext), saldo_fim


def ler_titulos(con):
    """Títulos que já tiveram dinheiro movimentado (pagos ou recebidos)."""
    con.row_factory = sqlite3.Row
    tit = []
    for r in con.execute("select * from contas_pagar where data_pagamento is not null"):
        tit.append({"id": r["titulo_id"], "lado": "Pagar", "nome": r["fornecedor"], "categoria": r["categoria"],
                    "documento": r["documento"], "data": data(r["data_pagamento"]), "valor": -r["valor_pago"],
                    "forma": r["forma_pagamento"], "nosso_numero": None,
                    "texto": palavras(r["fornecedor"] + " " + APELIDOS.get(r["categoria"], ""))})
    for r in con.execute("select * from contas_receber where data_pagamento is not null"):
        tit.append({"id": r["titulo_id"], "lado": "Receber", "nome": r["pagador"], "categoria": "Recebimento",
                    "documento": f"{r['numero_pedido']} parc. {r['parcela']}", "data": data(r["data_pagamento"]),
                    "valor": r["valor_recebido"], "forma": r["forma_recebimento"], "nosso_numero": r["nosso_numero"],
                    "texto": palavras(r["pagador"] + " " + APELIDOS.get(r["pagador"], "")
                                      + (" CAMBIO EXPORTACAO" if r["forma_recebimento"] == "Câmbio" else ""))})
    con.row_factory = None
    return tit


# --------------------------------------------------------------------------- #
# conciliação
# --------------------------------------------------------------------------- #
def semelhanca(historico, texto_titulo):
    """Fração das palavras do histórico que batem com o nome do título (aceita a última truncada)."""
    h = palavras(historico, PALAVRAS_NOME | PALAVRAS_BANCO)
    if not h:
        return 0.3
    acertos = sum(1 for p in h if any(t == p or t.startswith(p) for t in texto_titulo))
    return acertos / len(h)


def conciliar(extrato, titulos):
    por_valor = defaultdict(list)
    for t in titulos:
        por_valor[centavos(t["valor"])].append(t)
    pares = []
    for e in extrato:
        for t in por_valor.get(centavos(e["valor"]), []):
            dias = (e["data"] - t["data"]).days
            # pagamento sai no mesmo dia; boleto recebido cai em D+1 (até D+4 com fim de semana e feriado)
            if not (-1 <= dias <= 3 if t["lado"] == "Pagar" else 0 <= dias <= 4):
                continue
            sem = semelhanca(e["historico"], t["texto"])
            nn = bool(t["nosso_numero"] and t["nosso_numero"] in e["historico"])
            if sem < .5 and not nn:
                continue
            pontos = 100 - 8 * abs(dias) + 40 * sem + (100 if nn else 0)
            pares.append((pontos, e["id"], t["id"], dias, "nosso número" if nn else f"valor, data e nome ({sem:.0%})"))
    pares.sort(key=lambda p: -p[0])
    usado_e, usado_t, vinculo = set(), set(), {}
    for pontos, eid, tid, dias, criterio in pares:
        if eid in usado_e or tid in usado_t:
            continue
        usado_e.add(eid)
        usado_t.add(tid)
        vinculo[eid] = (tid, dias, criterio)
    return vinculo


def classificar(extrato, titulos, vinculo, ultimo_dia):
    tit_by = {t["id"]: t for t in titulos}
    linhas = []
    for e in extrato:
        if e["id"] in vinculo:
            tid, dias, criterio = vinculo[e["id"]]
            t = tit_by[tid]
            st = "Conciliado"
            obs = f"{t['lado']} {tid} · {criterio}" + (f" · {dias:+d} dia(s)" if dias else "")
        elif ENCARGO.match(e["historico"]):
            t, st, obs = None, "Encargo bancário", "Lançar como despesa bancária"
        elif OPERACAO_BANCARIA.match(e["historico"]):
            t, st, obs = None, "Operação bancária", "Lançar no controle de empréstimos"
        else:
            t, st, obs = None, "Sem título", ("Crédito sem origem: identificar com o banco ou com o cliente"
                                              if e["valor"] > 0 else "Saída sem título: localizar o comprovante")
        linhas.append({**e, "status": st, "titulo": t, "observacao": obs})
    conciliados = {v[0] for v in vinculo.values()}
    inicio = min(e["data"] for e in extrato)
    sem_banco = []
    for t in titulos:
        if t["id"] in conciliados or not (inicio <= t["data"] <= ultimo_dia):
            continue
        if t["lado"] == "Receber" and t["forma"] == "Boleto" and (ultimo_dia - t["data"]).days <= 4:
            motivo = "Crédito em trânsito: boleto pago no fim do período, compensa no próximo extrato"
        elif t["lado"] == "Receber":
            motivo = "Baixado como recebido, mas o dinheiro não entrou no banco"
        else:
            motivo = "Baixado como pago, mas não saiu do banco"
        sem_banco.append({**t, "motivo": motivo})
    return linhas, sem_banco


# --------------------------------------------------------------------------- #
# contas a pagar
# --------------------------------------------------------------------------- #
def analisar_pagar(con, hoje):
    con.row_factory = sqlite3.Row
    cp = [dict(r) for r in con.execute("select * from contas_pagar")]
    con.row_factory = None
    grupos = defaultdict(list)
    for c in cp:
        if c["data_pagamento"]:
            grupos[(c["fornecedor_id"], c["documento"], c["valor"])].append(c)
    duplicidades = []
    for (_, doc, valor), lista in grupos.items():
        if len(lista) > 1:
            lista.sort(key=lambda c: c["data_pagamento"])
            for extra in lista[1:]:
                duplicidades.append({"fornecedor": extra["fornecedor"], "documento": doc, "valor": valor,
                                     "primeiro": lista[0]["titulo_id"], "pago_1": lista[0]["data_pagamento"],
                                     "duplicado": extra["titulo_id"], "pago_2": extra["data_pagamento"]})
    vencidos = []
    for c in cp:
        if c["status"] == "Vencido" or (not c["data_pagamento"] and data(c["data_vencimento"]) < hoje):
            dias = (hoje - data(c["data_vencimento"])).days
            vencidos.append({**c, "dias_atraso": dias,
                             "juros_estimados": round(c["valor"] * (.02 + .00033 * dias), 2)})
    agenda = sorted([c for c in cp if not c["data_pagamento"] and data(c["data_vencimento"]) >= hoje],
                    key=lambda c: (c["data_vencimento"], -c["valor"]))
    juros_pagos = round(sum(c["valor_juros_multa"] or 0 for c in cp), 2)
    atrasados = sum(1 for c in cp if c["status"] == "Pago com atraso")

    integracao = None
    if TITULOS_PROJETO_1.exists():
        chaves = {(c["fornecedor_id"], c["documento"]) for c in cp}
        with open(TITULOS_PROJETO_1, encoding="utf-8-sig") as fh:
            novos = list(csv.DictReader(fh))
        faltam = [n for n in novos if (n["fornecedor_id"], n["documento"]) not in chaves]
        integracao = {"recebidos": len(novos), "ja_lancados": len(novos) - len(faltam), "faltam": faltam}
    return {"duplicidades": duplicidades, "vencidos": vencidos, "agenda": agenda, "juros_pagos": juros_pagos,
            "pagos_com_atraso": atrasados, "integracao": integracao}


# --------------------------------------------------------------------------- #
# planilha
# --------------------------------------------------------------------------- #
CORES = {"Conciliado": "D8EBDD", "Encargo bancário": "E6ECF5", "Operação bancária": "E6ECF5",
         "Sem título": "F8D3CF"}
MOEDA = 'R$ #,##0.00;[Red]-R$ #,##0.00'


def aba(wb, titulo, colunas, linhas, moeda=(), datas=(), cor_col=None):
    ws = wb.create_sheet(titulo)
    ws.append(colunas)
    for l in linhas:
        ws.append(l)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F5130")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, col in enumerate(colunas, 1):
        larg = max([len(col)] + [len(str(l[i - 1] or "")) for l in linhas[:300]])
        ws.column_dimensions[get_column_letter(i)].width = min(55, max(10, larg + 2))
        fmt = MOEDA if col in moeda else "DD/MM/YYYY" if col in datas else None
        if fmt:
            for (cel,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                cel.number_format = fmt
    if cor_col is not None:
        for row in ws.iter_rows(min_row=2):
            cor = CORES.get(row[cor_col].value)
            if cor:
                row[cor_col].fill = PatternFill("solid", fgColor=cor)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def gerar_planilha(destino, r):
    wb = Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("Resumo")
    ws["A1"] = "Contas a pagar e conciliação bancária"
    ws["A1"].font = Font(bold=True, size=14, color="1F5130")
    ws["A2"] = f"Extrato de {r['periodo'][0]:%d/%m/%Y} a {r['periodo'][1]:%d/%m/%Y} · referência {r['hoje']:%d/%m/%Y}"
    for k, (rot, v) in enumerate(r["numeros"], 4):
        ws.cell(k, 1, rot).font = Font(bold=True)
        c = ws.cell(k, 2, v)
        if isinstance(v, float):
            c.number_format = MOEDA
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 20

    pend = []
    for l in r["extrato"]:
        if l["status"] == "Sem título":
            pend.append(["Lançamento sem título", l["data"], l["historico"], l["valor"], l["observacao"]])
    for d in r["pagar"]["duplicidades"]:
        pend.append(["Pago em duplicidade", data(d["pago_2"]), f"{d['fornecedor']} · {d['documento']}",
                     -d["valor"], f"{d['duplicado']} repete {d['primeiro']} (pago em {data(d['pago_1']):%d/%m/%Y}). "
                                  "Pedir estorno ou abater na próxima fatura."])
    for v in r["pagar"]["vencidos"]:
        pend.append(["Vencido sem pagamento", data(v["data_vencimento"]), f"{v['fornecedor']} · {v['documento']}",
                     -v["valor"], f"{v['dias_atraso']} dias de atraso, juros estimados R$ {v['juros_estimados']:,.2f}"])
    for t in r["sem_banco"]:
        pend.append([t["motivo"].split(":")[0], t["data"], f"{t['nome']} · {t['documento']}", t["valor"], t["motivo"]])
    aba(wb, "Pendências", ["Tipo", "Data", "Descrição", "Valor", "O que fazer"], pend, moeda={"Valor"}, datas={"Data"})

    aba(wb, "Agenda de pagamentos", ["Vencimento", "Fornecedor", "Documento", "Categoria", "Valor", "Forma"],
        [[data(c["data_vencimento"]), c["fornecedor"], c["documento"], c["categoria"], c["valor"],
          c["forma_pagamento"]] for c in r["pagar"]["agenda"]], moeda={"Valor"}, datas={"Vencimento"})

    aba(wb, "Extrato conciliado",
        ["Data", "Histórico do banco", "Valor", "Status", "Título", "Nome no título", "Documento", "Como casou"],
        [[l["data"], l["historico"], l["valor"], l["status"], l["titulo"]["id"] if l["titulo"] else None,
          l["titulo"]["nome"] if l["titulo"] else None, l["titulo"]["documento"] if l["titulo"] else None,
          l["observacao"]] for l in r["extrato"]], moeda={"Valor"}, datas={"Data"}, cor_col=3)
    wb.save(destino)


# --------------------------------------------------------------------------- #
# painel
# --------------------------------------------------------------------------- #
def gerar_painel(destino, r):
    def iso(d):
        return data(d).isoformat() if d else None

    ext = [{"d": l["data"].isoformat(), "h": l["historico"], "v": l["valor"], "s": l["status"],
            "t": l["titulo"]["id"] if l["titulo"] else None, "n": l["titulo"]["nome"] if l["titulo"] else None,
            "doc": l["titulo"]["documento"] if l["titulo"] else None, "o": l["observacao"]} for l in r["extrato"]]
    pend = []
    for l in r["extrato"]:
        if l["status"] == "Sem título":
            pend.append({"tipo": "Lançamento sem título", "data": l["data"].isoformat(), "desc": l["historico"],
                         "valor": l["valor"], "acao": l["observacao"]})
    for d in r["pagar"]["duplicidades"]:
        pend.append({"tipo": "Pago em duplicidade", "data": iso(d["pago_2"]),
                     "desc": f"{d['fornecedor']} · {d['documento']}", "valor": -d["valor"],
                     "acao": f"{d['duplicado']} repete {d['primeiro']}, já pago em {data(d['pago_1']):%d/%m/%Y}. "
                             "Pedir estorno ou abater na próxima fatura."})
    for v in r["pagar"]["vencidos"]:
        pend.append({"tipo": "Vencido sem pagamento", "data": iso(v["data_vencimento"]),
                     "desc": f"{v['fornecedor']} · {v['documento']}", "valor": -v["valor"],
                     "acao": f"{v['dias_atraso']} dias de atraso. Juros estimados de R$ "
                             f"{v['juros_estimados']:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                             + ". Pagar ou negociar com o fornecedor."})
    for t in r["sem_banco"]:
        tipo, acao = t["motivo"].split(": ", 1) if ": " in t["motivo"] else (t["motivo"], "")
        pend.append({"tipo": tipo, "data": t["data"].isoformat(), "desc": f"{t['nome']} · {t['documento']}",
                     "valor": t["valor"], "acao": acao or "Conferir a baixa no sistema."})
    enc = defaultdict(float)
    for l in r["extrato"]:
        if l["status"] == "Encargo bancário":
            enc[l["data"].strftime("%Y-%m")] += l["valor"]
    dados = {
        "gerado_em": f"{dt.datetime.now():%d/%m/%Y %H:%M}", "hoje": r["hoje"].isoformat(),
        "periodo": [r["periodo"][0].isoformat(), r["periodo"][1].isoformat()],
        "saldo_final": r["saldo_final"], "segundos": r["segundos"], "k": r["k"], "pendencias": pend,
        "encargos_mes": sorted(enc.items()),
        "agenda": [{"venc": c["data_vencimento"], "forn": c["fornecedor"], "doc": c["documento"],
                    "cat": c["categoria"], "valor": c["valor"]} for c in r["pagar"]["agenda"]],
        "extrato": ext,
        "integracao": {k: v for k, v in (r["pagar"]["integracao"] or {}).items() if k != "faltam"},
    }
    js = json.dumps(dados, ensure_ascii=False).replace("</", "<\\/")
    modelo = (AQUI / "painel_modelo.html").read_text(encoding="utf-8")
    destino.write_text(modelo.replace("/*__DADOS__*/null", js), encoding="utf-8")


# --------------------------------------------------------------------------- #
def executar(ofx=None, hoje=HOJE_PADRAO):
    inicio = time.perf_counter()
    hoje = dt.date.fromisoformat(hoje)
    con = sqlite3.connect(BASE / "metalurgica_modelo.sqlite")
    extrato, saldo_ini, saldo_fim = ler_ofx(ofx) if ofx else ler_extrato_base(con)
    titulos = ler_titulos(con)
    ultimo = max(e["data"] for e in extrato)
    vinculo = conciliar(extrato, titulos)
    linhas, sem_banco = classificar(extrato, titulos, vinculo, ultimo)
    pagar = analisar_pagar(con, hoje)
    con.close()

    st = Counter(l["status"] for l in linhas)
    soma = lambda s: round(sum(l["valor"] for l in linhas if l["status"] == s), 2)
    ate30 = [c for c in pagar["agenda"] if data(c["data_vencimento"]) <= hoje + dt.timedelta(days=30)]
    k = {
        "lancamentos": len(linhas), "conciliados": st["Conciliado"],
        "pct_auto": round(st["Conciliado"] / len(linhas) * 100, 1),
        "sem_titulo": st["Sem título"], "sem_titulo_valor": round(sum(abs(l["valor"]) for l in linhas
                                                                     if l["status"] == "Sem título"), 2),
        "encargos": soma("Encargo bancário"),
        "duplicidades": len(pagar["duplicidades"]),
        "duplicidades_valor": round(sum(d["valor"] for d in pagar["duplicidades"]), 2),
        "vencidos": len(pagar["vencidos"]), "vencidos_valor": round(sum(v["valor"] for v in pagar["vencidos"]), 2),
        "transito": sum(1 for t in sem_banco if t["motivo"].startswith("Crédito em trânsito")),
        "transito_valor": round(sum(t["valor"] for t in sem_banco if t["motivo"].startswith("Crédito em trânsito")), 2),
        "a_pagar_30": round(sum(c["valor"] for c in ate30), 2), "a_pagar_30_qtd": len(ate30),
        "juros_pagos": pagar["juros_pagos"], "pagos_com_atraso": pagar["pagos_com_atraso"],
    }
    r = {"hoje": hoje, "periodo": (min(e["data"] for e in extrato), ultimo), "saldo_inicial": saldo_ini,
         "saldo_final": saldo_fim, "extrato": linhas, "sem_banco": sem_banco, "pagar": pagar, "k": k,
         "segundos": round(time.perf_counter() - inicio, 2)}
    r["numeros"] = [
        ("Lançamentos no extrato", k["lancamentos"]),
        ("Conciliados automaticamente", k["conciliados"]),
        ("% conciliado automaticamente", k["pct_auto"]),
        ("Lançamentos sem título", k["sem_titulo"]),
        ("Encargos bancários (tarifas, juros, IOF)", k["encargos"]),
        ("Pagamentos em duplicidade", k["duplicidades"]),
        ("Valor pago em duplicidade", k["duplicidades_valor"]),
        ("Títulos vencidos sem pagamento", k["vencidos"]),
        ("Créditos em trânsito", k["transito"]),
        ("A pagar nos próximos 30 dias", k["a_pagar_30"]),
        ("Juros e multas pagos por atraso", k["juros_pagos"]),
        ("Saldo final do extrato", float(saldo_fim)),
        ("Tempo de processamento (s)", r["segundos"]),
    ]
    return r


def main():
    ap = argparse.ArgumentParser(description="Contas a pagar com conciliação bancária.")
    ap.add_argument("--ofx", type=Path, help="extrato OFX exportado do banco (padrão: extrato completo da base)")
    ap.add_argument("--hoje", default=HOJE_PADRAO, help="data de referência AAAA-MM-DD")
    ap.add_argument("--saida", type=Path, default=AQUI / "saida")
    args = ap.parse_args()
    r = executar(args.ofx, args.hoje)
    args.saida.mkdir(parents=True, exist_ok=True)
    planilha = args.saida / f"conciliacao_{dt.date.today():%Y-%m-%d}.xlsx"
    gerar_planilha(planilha, r)
    gerar_painel(args.saida / "painel.html", r)
    with open(args.saida / "encargos_a_lancar.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["data", "historico", "valor", "categoria", "centro_custo"])
        for l in r["extrato"]:
            if l["status"] == "Encargo bancário":
                w.writerow([l["data"].isoformat(), l["historico"], l["valor"], "Despesas bancárias", "Financeiro"])
    k = r["k"]
    print(f"{k['lancamentos']} lançamentos conciliados em {r['segundos']} s")
    print(f"  conciliados automaticamente  {k['conciliados']} ({k['pct_auto']}%)")
    print(f"  sem título                   {k['sem_titulo']}")
    print(f"  encargos bancários           R$ {k['encargos']:,.2f}")
    print(f"  pagos em duplicidade         {k['duplicidades']} (R$ {k['duplicidades_valor']:,.2f})")
    print(f"  vencidos sem pagamento       {k['vencidos']} (R$ {k['vencidos_valor']:,.2f})")
    print(f"  créditos em trânsito         {k['transito']} (R$ {k['transito_valor']:,.2f})")
    print(f"  outros títulos sem banco     {len(r['sem_banco']) - k['transito']}")
    if r["pagar"]["integracao"]:
        i = r["pagar"]["integracao"]
        print(f"  títulos do projeto 1         {i['ja_lancados']} de {i['recebidos']} já lançados")
    print(f"Planilha: {planilha}")
    print(f"Painel:   {args.saida / 'painel.html'}")


if __name__ == "__main__":
    main()
