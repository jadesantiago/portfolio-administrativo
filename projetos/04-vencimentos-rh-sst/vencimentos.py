#!/usr/bin/env python3
"""
Vencimentos de RH e segurança do trabalho.

Lê o cadastro de funcionários e confere, para cada pessoa ativa, o exame médico
periódico (ASO) e os treinamentos de NR que o cargo exige:

    NR-10  segurança em instalações elétricas      reciclagem a cada 2 anos
    NR-12  segurança em máquinas e equipamentos    validade de 2 anos (política da empresa)
    NR-35  trabalho em altura                       reciclagem a cada 2 anos
    ASO    exame médico periódico                   anual, conforme o PCMSO

Depois:
1. aponta quem está impedido de fazer o quê hoje (treinamento vencido ou sem registro);
2. monta a agenda dos próximos 90 dias, juntando em uma turma só quem precisa do
   mesmo treinamento, e calcula o custo previsto;
3. gera os avisos para cada setor e um arquivo de agenda (.ics) para o Outlook ou o Google Agenda.

Saídas em ./saida:
    vencimentos_<data>.xlsx      Resumo, Impedimentos, Agenda, Matriz e Setores
    painel.html                  painel visual, abre em qualquer navegador
    agenda_vencimentos.ics       exames e turmas para importar na agenda
    avisos/<setor>.txt           aviso para o responsável de cada setor

Uso:
    python vencimentos.py
    python vencimentos.py --hoje 2027-03-01
"""
import argparse
import datetime as dt
import json
import re
import sqlite3
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parents[1] / "base-de-dados" / "dados"
LOGO = AQUI.parents[1] / "base-de-dados" / "logo_metalurgica_modelo.svg"
HOJE_PADRAO = "2026-12-02"   # "hoje" da base fictícia
HORIZONTE = 90               # dias da agenda
ANTECEDENCIA_ASO = 15        # agendar o exame 15 dias antes de vencer
PRAZO_TURMA = 7              # dias para contratar uma turma de treinamento

ITENS = {  # item: (coluna da validade, o que a pessoa não pode fazer sem ele, nome longo)
    "ASO": ("vencimento_aso", None, "Exame médico periódico"),
    "NR-10": ("nr10_validade", "fazer serviços em instalações elétricas", "Segurança em instalações elétricas"),
    "NR-12": ("nr12_validade", "operar máquinas e equipamentos", "Segurança em máquinas e equipamentos"),
    "NR-35": ("nr35_validade", "trabalhar em altura", "Trabalho em altura"),
}
PRECO = {"ASO": 95.0, "NR-10": 480.0, "NR-12": 290.0, "NR-35": 340.0}  # referência por pessoa; ajuste à realidade

VENCIDO, SEM, ATE30, ATE60, EM_DIA, NAO = ("Vencido", "Sem registro", "Vence em até 30 dias",
                                           "Vence em 31 a 60 dias", "Em dia", "Não exigido")
GRAVES = (VENCIDO, SEM)


def data(s):
    return dt.date.fromisoformat(s) if s else None


def dia_util(d):
    """Empurra sábado e domingo para a segunda-feira."""
    return d + dt.timedelta(days=(7 - d.weekday()) % 7 if d.weekday() >= 5 else 0)


def classificar(validade, hoje, exigido=True):
    if not exigido:
        return NAO, None
    if validade is None:
        return SEM, None
    dias = (validade - hoje).days
    if dias < 0:
        return VENCIDO, dias
    if dias <= 30:
        return ATE30, dias
    if dias <= 60:
        return ATE60, dias
    return EM_DIA, dias


def ler_funcionarios(con):
    con.row_factory = sqlite3.Row
    return [dict(r) for r in con.execute("select * from funcionarios where situacao = 'Ativo' order by matricula")]


def avaliar(funcionarios, hoje):
    pessoas = []
    for f in funcionarios:
        exigidas = {n for n in (f["nrs_exigidas"] or "").split(";") if n}
        itens = {}
        for item, (coluna, _, _) in ITENS.items():
            exigido = item == "ASO" or item in exigidas
            validade = data(f[coluna])
            status, dias = classificar(validade, hoje, exigido)
            itens[item] = {"status": status, "validade": validade, "dias": dias}
        impedimentos = [ITENS[i][1] for i, v in itens.items() if i != "ASO" and v["status"] in GRAVES]
        pessoas.append({
            "matricula": f["matricula"], "nome": f["nome"], "email": f["email"], "setor": f["setor"],
            "cargo": f["cargo"], "admissao": data(f["data_admissao"]), "itens": itens,
            "impedimentos": impedimentos,
            "aso_atrasado": itens["ASO"]["status"] in GRAVES,
            "regular": not any(v["status"] in GRAVES for v in itens.values()),
        })
    return pessoas


def montar_agenda(pessoas, hoje):
    """Exames individuais e turmas de treinamento para os próximos HORIZONTE dias."""
    limite = hoje + dt.timedelta(days=HORIZONTE)
    exames, por_nr = [], defaultdict(list)
    for p in pessoas:
        for item, v in p["itens"].items():
            if v["status"] == NAO or (v["validade"] and v["validade"] > limite):
                continue
            if item == "ASO":
                alvo = max(hoje + dt.timedelta(days=1), v["validade"] - dt.timedelta(days=ANTECEDENCIA_ASO))
                exames.append({"data": dia_util(alvo), "pessoa": p, "item": item, **v})
            else:
                por_nr[item].append({"pessoa": p, "item": item, **v})
    exames.sort(key=lambda e: (e["data"], e["pessoa"]["nome"]))

    turmas = []
    for nr, lista in sorted(por_nr.items()):
        # uma turma só por NR: quem vence nos próximos 90 dias entra junto e recicla antes,
        # assim a empresa paga um instrutor uma vez em vez de várias
        urgente = any(x["status"] in GRAVES or x["status"] == ATE30 for x in lista)
        mais_cedo = min((x["validade"] for x in lista if x["validade"]), default=hoje)
        alvo = hoje + dt.timedelta(days=PRAZO_TURMA) if urgente else max(
            hoje + dt.timedelta(days=PRAZO_TURMA), mais_cedo - dt.timedelta(days=20))
        lista.sort(key=lambda x: (x["validade"] or dt.date.min, x["pessoa"]["nome"]))
        turmas.append({"nr": nr, "nome": ITENS[nr][2], "data": dia_util(alvo), "urgente": urgente,
                       "participantes": lista, "custo": PRECO[nr] * len(lista)})
    custo = sum(PRECO["ASO"] for _ in exames) + sum(t["custo"] for t in turmas)
    return exames, turmas, round(custo, 2)


def previsao_mensal(pessoas, hoje, meses=12):
    """Quantos vencimentos caem em cada um dos próximos 12 meses, por item."""
    chaves = []
    a, m = hoje.year, hoje.month
    for _ in range(meses):
        chaves.append(f"{a}-{m:02d}")
        a, m = (a + 1, 1) if m == 12 else (a, m + 1)
    cont = {k: Counter() for k in chaves}
    for p in pessoas:
        for item, v in p["itens"].items():
            if v["validade"] and v["validade"] >= hoje:
                k = v["validade"].strftime("%Y-%m")
                if k in cont:
                    cont[k][item] += 1
    return [{"mes": k, **{i: cont[k][i] for i in ITENS}, "total": sum(cont[k].values())} for k in chaves]


def resumo_setores(pessoas):
    grupos = defaultdict(list)
    for p in pessoas:
        grupos[p["setor"]].append(p)
    linhas = []
    for setor, ps in grupos.items():
        imp = sum(1 for p in ps if p["impedimentos"])
        linhas.append({"setor": setor, "pessoas": len(ps), "impedidas": imp,
                       "aso_atrasado": sum(1 for p in ps if p["aso_atrasado"]),
                       "regulares": sum(1 for p in ps if p["regular"]),
                       "disponivel_pct": round((len(ps) - imp) / len(ps) * 100, 1)})
    linhas.sort(key=lambda s: (s["disponivel_pct"], -s["pessoas"]))
    return linhas


def executar(hoje=HOJE_PADRAO):
    hoje = dt.date.fromisoformat(hoje)
    con = sqlite3.connect(BASE / "metalurgica_modelo.sqlite")
    pessoas = avaliar(ler_funcionarios(con), hoje)
    con.close()
    exames, turmas, custo = montar_agenda(pessoas, hoje)
    todos = [v for p in pessoas for v in p["itens"].values() if v["status"] != NAO]
    st = Counter(v["status"] for v in todos)
    k = {
        "pessoas": len(pessoas),
        "regulares": sum(1 for p in pessoas if p["regular"]),
        "regulares_pct": round(sum(1 for p in pessoas if p["regular"]) / len(pessoas) * 100, 1),
        "impedidas": sum(1 for p in pessoas if p["impedimentos"]),
        "aso_atrasado": sum(1 for p in pessoas if p["aso_atrasado"]),
        "nr_vencidas": sum(1 for p in pessoas for i, v in p["itens"].items() if i != "ASO" and v["status"] in GRAVES),
        "vencem_30": st[ATE30], "vencem_60": st[ATE60],
        "itens": len(todos), "itens_status": dict(st),
        "exames_90": len(exames), "turmas_90": len(turmas),
        "pessoas_turmas": sum(len(t["participantes"]) for t in turmas), "custo_90": custo,
    }
    return {"hoje": hoje, "pessoas": pessoas, "exames": exames, "turmas": turmas, "k": k,
            "setores": resumo_setores(pessoas), "mensal": previsao_mensal(pessoas, hoje)}


# --------------------------------------------------------------------------- #
# textos
# --------------------------------------------------------------------------- #
def fdata(d):
    return d.strftime("%d/%m/%Y") if d else "sem registro"


def brl(v):
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def dias_txt(n):
    return "1 dia" if n == 1 else f"{n} dias"


def acao_pessoa(p, hoje):
    partes = []
    for item, v in p["itens"].items():
        if v["status"] == VENCIDO:
            partes.append(f"{item} venceu em {fdata(v['validade'])} ({dias_txt(-v['dias'])})")
        elif v["status"] == SEM:
            partes.append(f"{item} exigido pelo cargo, sem registro de treinamento")
    frase = "; ".join(partes) + "."
    if p["impedimentos"]:
        frase += " Até reciclar, não pode " + " nem ".join(p["impedimentos"]) + "."
    if p["aso_atrasado"]:
        frase += " Agendar o exame periódico com prioridade."
    return frase


def sem_acento(s):
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()


def gerar_avisos(pasta, r):
    pasta.mkdir(parents=True, exist_ok=True)
    for velho in pasta.glob("*.txt"):
        velho.unlink()
    hoje = r["hoje"]
    por_setor = defaultdict(list)
    for p in r["pessoas"]:
        por_setor[p["setor"]].append(p)
    exames_de = defaultdict(list)
    for e in r["exames"]:
        exames_de[e["pessoa"]["matricula"]].append(e)
    turma_de = defaultdict(list)
    for t in r["turmas"]:
        for x in t["participantes"]:
            turma_de[x["pessoa"]["matricula"]].append(t)
    gerados = []
    for setor, ps in sorted(por_setor.items()):
        imp = [p for p in ps if p["impedimentos"] or p["aso_atrasado"]]
        prox = [p for p in ps if p["matricula"] in exames_de or p["matricula"] in turma_de]
        if not imp and not prox:
            continue
        l = [f"Assunto: {setor} | vencimentos de ASO e treinamentos de NR em {hoje:%d/%m/%Y}", "",
             f"Ao responsável pelo setor {setor},", ""]
        if imp:
            l.append("PENDÊNCIAS QUE JÁ VALEM HOJE")
            for p in imp:
                l.append(f"- {p['nome']} ({p['cargo']}): {acao_pessoa(p, hoje)}")
            l.append("")
        if prox:
            l.append(f"AGENDA DOS PRÓXIMOS {HORIZONTE} DIAS (liberar a pessoa no dia)")
            itens = []
            for p in prox:
                for e in exames_de[p["matricula"]]:
                    itens.append((e["data"], p["nome"], f"exame periódico (ASO vence em {fdata(e['validade'])})"))
                for t in turma_de[p["matricula"]]:
                    itens.append((t["data"], p["nome"], f"turma de reciclagem {t['nr']}"))
            for d, nome, oque in sorted(itens):
                l.append(f"- {d:%d/%m} {nome}: {oque}")
            l.append("")
        l += ["Qualquer troca de data, avisar o RH com pelo menos 2 dias de antecedência.", "",
              "RH e Segurança do Trabalho · Metalúrgica Modelo"]
        nome = re.sub(r"[^a-z0-9]+", "_", sem_acento(setor).lower()).strip("_")
        destino = pasta / f"{nome}.txt"
        destino.write_text("\n".join(l) + "\n", encoding="utf-8")
        gerados.append(destino)
    return gerados


def ics_texto(s):
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def gerar_ics(destino, r):
    agora = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    ev = []

    def evento(uid, dia, titulo, desc):
        ev.extend(["BEGIN:VEVENT", f"UID:{uid}@metalurgica-modelo.example", f"DTSTAMP:{agora}",
                   f"DTSTART;VALUE=DATE:{dia:%Y%m%d}", f"DTEND;VALUE=DATE:{dia + dt.timedelta(days=1):%Y%m%d}",
                   f"SUMMARY:{ics_texto(titulo)}", f"DESCRIPTION:{ics_texto(desc)}",
                   "BEGIN:VALARM", "ACTION:DISPLAY", f"DESCRIPTION:{ics_texto(titulo)}", "TRIGGER:-P3D", "END:VALARM",
                   "END:VEVENT"])

    for e in r["exames"]:
        p = e["pessoa"]
        evento(f"aso-{p['matricula']}-{e['data']:%Y%m%d}", e["data"], f"ASO periódico: {p['nome']}",
               f"{p['cargo']} · {p['setor']}\nASO atual vence em {fdata(e['validade'])}.")
    for t in r["turmas"]:
        nomes = "\n".join(f"- {x['pessoa']['nome']} ({x['pessoa']['setor']}), vence {fdata(x['validade'])}"
                          for x in t["participantes"])
        evento(f"turma-{t['nr']}-{t['data']:%Y%m%d}", t["data"],
               f"Turma de reciclagem {t['nr']} ({len(t['participantes'])} pessoas)",
               f"{t['nome']}\nCusto previsto: {brl(t['custo'])}\n{nomes}")
    linhas = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Metalurgica Modelo//Vencimentos RH//PT",
              "CALSCALE:GREGORIAN", "METHOD:PUBLISH", *ev, "END:VCALENDAR"]
    destino.write_bytes(("\r\n".join(linhas) + "\r\n").encode("utf-8"))
    return sum(1 for x in ev if x == "BEGIN:VEVENT")


# --------------------------------------------------------------------------- #
# planilha
# --------------------------------------------------------------------------- #
CORES = {VENCIDO: "F8DFDB", SEM: "F8DFDB", ATE30: "FBEFCC", ATE60: "FFF7E0", EM_DIA: "E0F0E5", NAO: "F2F2F2"}


def aba(wb, titulo, colunas, linhas, datas=(), moeda=(), larguras=None):
    ws = wb.create_sheet(titulo)
    ws.append(colunas)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F5130")
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for l in linhas:
        ws.append(l)
    for j, nome in enumerate(colunas, 1):
        letra = get_column_letter(j)
        for c in ws[letra][1:]:
            if nome in datas:
                c.number_format = "DD/MM/YYYY"
            elif nome in moeda:
                c.number_format = 'R$ #,##0.00'
        largura = (larguras or {}).get(nome) or min(60, max(10, *(len(str(c.value or "")) + 2 for c in ws[letra])))
        ws.column_dimensions[letra].width = largura
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def gerar_planilha(destino, r):
    wb = Workbook()
    wb.remove(wb.active)
    k = r["k"]
    ws = wb.create_sheet("Resumo")
    ws["A1"] = "Vencimentos de ASO e treinamentos de NR"
    ws["A1"].font = Font(bold=True, size=14, color="1F5130")
    ws["A2"] = f"Referência {r['hoje']:%d/%m/%Y} · Metalúrgica Modelo Ltda. (dados fictícios)"
    numeros = [("Pessoas ativas", k["pessoas"]), ("Pessoas totalmente regulares", k["regulares"]),
               ("% regulares", k["regulares_pct"]), ("Pessoas impedidas de alguma atividade", k["impedidas"]),
               ("Pessoas com ASO em atraso", k["aso_atrasado"]), ("Treinamentos de NR vencidos ou sem registro", k["nr_vencidas"]),
               ("Itens que vencem em até 30 dias", k["vencem_30"]), ("Itens que vencem em 31 a 60 dias", k["vencem_60"]),
               (f"Exames a agendar ({HORIZONTE} dias)", k["exames_90"]), (f"Turmas de reciclagem ({HORIZONTE} dias)", k["turmas_90"]),
               (f"Custo previsto ({HORIZONTE} dias)", k["custo_90"])]
    for i, (rot, v) in enumerate(numeros, 4):
        ws.cell(i, 1, rot).font = Font(bold=True)
        c = ws.cell(i, 2, v)
        if isinstance(v, float) and "Custo" in rot:
            c.number_format = 'R$ #,##0.00'
    ws.cell(len(numeros) + 5, 1, "Preços de referência por pessoa (ajuste à realidade da empresa)").font = Font(italic=True)
    for i, (item, preco) in enumerate(PRECO.items(), len(numeros) + 6):
        ws.cell(i, 1, item)
        ws.cell(i, 2, preco).number_format = 'R$ #,##0.00'
    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 16

    imp = [p for p in r["pessoas"] if not p["regular"]]
    imp.sort(key=lambda p: (not p["impedimentos"], p["setor"], p["nome"]))
    aba(wb, "Impedimentos", ["Matrícula", "Nome", "Setor", "Cargo", "Não pode fazer", "O que fazer"],
        [[p["matricula"], p["nome"], p["setor"], p["cargo"], "; ".join(p["impedimentos"]) or "—",
          acao_pessoa(p, r["hoje"])] for p in imp], larguras={"O que fazer": 90})

    ag = [[e["data"], "Exame periódico (ASO)", e["pessoa"]["nome"], e["pessoa"]["setor"], e["validade"],
           e["status"], PRECO["ASO"]] for e in r["exames"]]
    for t in r["turmas"]:
        for x in t["participantes"]:
            ag.append([t["data"], f"Turma de reciclagem {t['nr']}", x["pessoa"]["nome"], x["pessoa"]["setor"],
                       x["validade"], x["status"], PRECO[t["nr"]]])
    ag.sort(key=lambda a: (a[0], a[1], a[2]))
    aba(wb, f"Agenda {HORIZONTE} dias", ["Data sugerida", "O quê", "Pessoa", "Setor", "Vence em", "Situação", "Custo"],
        ag, datas={"Data sugerida", "Vence em"}, moeda={"Custo"})

    ws = aba(wb, "Matriz", ["Matrícula", "Nome", "Setor", "Cargo", *ITENS],
             [[p["matricula"], p["nome"], p["setor"], p["cargo"],
               *[(v["validade"] if v["validade"] else ("—" if v["status"] == NAO else "SEM REGISTRO"))
                 for v in p["itens"].values()]] for p in r["pessoas"]],
             datas=set(ITENS), larguras={i: 14 for i in ITENS})
    for lin, p in enumerate(r["pessoas"], 2):
        for col, v in enumerate(p["itens"].values(), 5):
            ws.cell(lin, col).fill = PatternFill("solid", fgColor=CORES[v["status"]])
    leg = len(r["pessoas"]) + 3
    for i, (st, cor) in enumerate(CORES.items()):
        c = ws.cell(leg + i, 2, st)
        c.fill = PatternFill("solid", fgColor=cor)

    aba(wb, "Setores", ["Setor", "Pessoas", "Impedidas", "ASO em atraso", "Regulares", "% disponível"],
        [[s["setor"], s["pessoas"], s["impedidas"], s["aso_atrasado"], s["regulares"], s["disponivel_pct"]]
         for s in r["setores"]])
    wb.save(destino)


# --------------------------------------------------------------------------- #
# painel
# --------------------------------------------------------------------------- #
def gerar_painel(destino, r):
    iso = lambda d: d.isoformat() if d else None
    pessoas = [{"m": p["matricula"], "n": p["nome"], "s": p["setor"], "c": p["cargo"], "imp": p["impedimentos"],
                "aso": p["aso_atrasado"], "ok": p["regular"], "acao": acao_pessoa(p, r["hoje"]) if not p["regular"] else "",
                "it": {i: {"st": v["status"], "v": iso(v["validade"]), "d": v["dias"]} for i, v in p["itens"].items()}}
               for p in r["pessoas"]]
    dados = {
        "gerado_em": f"{dt.datetime.now():%d/%m/%Y %H:%M}", "hoje": r["hoje"].isoformat(), "horizonte": HORIZONTE,
        "k": r["k"], "pessoas": pessoas, "setores": r["setores"], "mensal": r["mensal"], "preco": PRECO,
        "exames": [{"d": iso(e["data"]), "m": e["pessoa"]["matricula"], "v": iso(e["validade"]), "st": e["status"]}
                   for e in r["exames"]],
        "turmas": [{"nr": t["nr"], "nome": t["nome"], "d": iso(t["data"]), "urg": t["urgente"], "custo": t["custo"],
                    "p": [{"m": x["pessoa"]["matricula"], "v": iso(x["validade"]), "st": x["status"]}
                          for x in t["participantes"]]} for t in r["turmas"]],
    }
    js = json.dumps(dados, ensure_ascii=False).replace("</", "<\\/")
    logo = LOGO.read_text(encoding="utf-8").replace("<svg ", '<svg class="logo" ', 1)
    modelo = (AQUI / "painel_modelo.html").read_text(encoding="utf-8")
    destino.write_text(modelo.replace("/*__DADOS__*/null", js).replace("<!--__LOGO__-->", logo), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description="Vencimentos de ASO e treinamentos de NR.")
    ap.add_argument("--hoje", default=HOJE_PADRAO, help="data de referência AAAA-MM-DD")
    ap.add_argument("--saida", type=Path, default=AQUI / "saida")
    args = ap.parse_args()
    r = executar(args.hoje)
    args.saida.mkdir(parents=True, exist_ok=True)
    planilha = args.saida / f"vencimentos_{r['hoje']:%Y-%m-%d}.xlsx"
    gerar_planilha(planilha, r)
    gerar_painel(args.saida / "painel.html", r)
    eventos = gerar_ics(args.saida / "agenda_vencimentos.ics", r)
    avisos = gerar_avisos(args.saida / "avisos", r)
    k = r["k"]
    print(f"{k['pessoas']} pessoas ativas conferidas em {r['hoje']:%d/%m/%Y}")
    print(f"  totalmente regulares         {k['regulares']} ({k['regulares_pct']}%)")
    print(f"  impedidas de alguma atividade {k['impedidas']}")
    print(f"  ASO em atraso                {k['aso_atrasado']}")
    print(f"  vencem em até 30 dias        {k['vencem_30']} itens")
    print(f"  agenda {HORIZONTE} dias              {k['exames_90']} exames, {k['turmas_90']} turmas "
          f"({k['pessoas_turmas']} pessoas), custo previsto {brl(k['custo_90'])}")
    for s in r["setores"][:3]:
        print(f"  setor mais afetado           {s['setor']}: {s['disponivel_pct']}% disponível")
    print(f"Planilha: {planilha}")
    print(f"Painel:   {args.saida / 'painel.html'}")
    print(f"Agenda:   {args.saida / 'agenda_vencimentos.ics'} ({eventos} eventos)")
    print(f"Avisos:   {len(avisos)} setores em {args.saida / 'avisos'}")


if __name__ == "__main__":
    main()
