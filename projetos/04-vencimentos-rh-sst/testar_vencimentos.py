#!/usr/bin/env python3
"""
Testes dos vencimentos de ASO e NR.

1. Os números conferem com consultas SQL independentes (feitas aqui, não no script).
2. As regras de situação funcionam nas bordas (vence hoje, 30, 31, 60, 61 dias) e em casos fabricados.
3. A agenda cobre exatamente quem vence nos próximos 90 dias, sem faltar nem repetir ninguém,
   e só marca datas em dia útil.
4. O arquivo de agenda (.ics) tem um evento por exame e por turma, no formato que o Outlook lê.
5. Rodando numa data futura, sem renovações, as pendências só aumentam.

Uso: python testar_vencimentos.py
"""
import datetime as dt
import sqlite3
import sys
import tempfile
from pathlib import Path

import vencimentos as v

ok = True


def checar(cond, msg):
    global ok
    print(("  OK    " if cond else "  FALHA ") + msg)
    ok &= bool(cond)


HOJE = dt.date.fromisoformat(v.HOJE_PADRAO)
r = v.executar(v.HOJE_PADRAO)
k = r["k"]
con = sqlite3.connect(v.BASE / "metalurgica_modelo.sqlite")
sql = lambda s, *a: con.execute(s, a).fetchone()[0]

print("1. Números x consulta independente")
checar(k["pessoas"] == sql("select count(*) from funcionarios where situacao = 'Ativo'"), f"{k['pessoas']} pessoas ativas")
checar(k["aso_atrasado"] == sql("select count(*) from funcionarios where situacao = 'Ativo' and vencimento_aso < ?",
                                HOJE.isoformat()), f"{k['aso_atrasado']} ASO em atraso")
nr_sql = sum(sql(f"select count(*) from funcionarios where situacao = 'Ativo' and nrs_exigidas like ? "
                 f"and ({c} is null or {c} < ?)", f"%{n}%", HOJE.isoformat())
             for n, c in (("NR-10", "nr10_validade"), ("NR-12", "nr12_validade"), ("NR-35", "nr35_validade")))
checar(k["nr_vencidas"] == nr_sql, f"{k['nr_vencidas']} treinamentos de NR vencidos ou sem registro")
checar(sum(s["pessoas"] for s in r["setores"]) == k["pessoas"], "a soma dos setores dá o total de pessoas")
checar(sum(s["impedidas"] for s in r["setores"]) == k["impedidas"], "a soma dos impedidos por setor fecha")
checar(all(not p["regular"] for p in r["pessoas"] if p["impedimentos"] or p["aso_atrasado"]),
       "ninguém com pendência aparece como regular")

print("2. Regras de situação")
casos = [(-1, v.VENCIDO), (0, v.ATE30), (30, v.ATE30), (31, v.ATE60), (60, v.ATE60), (61, v.EM_DIA)]
for d, esperado in casos:
    st, _ = v.classificar(HOJE + dt.timedelta(days=d), HOJE)
    checar(st == esperado, f"vence em {d:>3} dias -> {esperado}")
checar(v.classificar(None, HOJE)[0] == v.SEM, "exigido e sem data -> Sem registro")
checar(v.classificar(None, HOJE, exigido=False)[0] == v.NAO, "não exigido pelo cargo -> Não exigido")
falso = {"matricula": "9999", "nome": "Teste", "email": "", "setor": "Teste", "cargo": "Teste",
         "data_admissao": "2020-01-01", "nrs_exigidas": "NR-10;NR-35", "vencimento_aso": "2027-06-01",
         "nr10_validade": None, "nr12_validade": None, "nr35_validade": (HOJE - dt.timedelta(days=3)).isoformat()}
p = v.avaliar([falso], HOJE)[0]
checar(p["itens"]["NR-10"]["status"] == v.SEM and p["itens"]["NR-12"]["status"] == v.NAO,
       "caso fabricado: NR-10 sem registro, NR-12 não exigida")
checar(len(p["impedimentos"]) == 2 and not p["aso_atrasado"], "caso fabricado: impedido de eletricidade e altura, ASO em dia")

print("3. Agenda dos próximos 90 dias")
limite = HOJE + dt.timedelta(days=v.HORIZONTE)
esperado = sorted((p["matricula"], i) for p in r["pessoas"] for i, x in p["itens"].items()
                  if x["status"] != v.NAO and (x["validade"] is None or x["validade"] <= limite))
na_agenda = sorted([(e["pessoa"]["matricula"], "ASO") for e in r["exames"]] +
                   [(x["pessoa"]["matricula"], t["nr"]) for t in r["turmas"] for x in t["participantes"]])
checar(na_agenda == esperado, f"{len(na_agenda)} itens agendados, nenhum faltando nem repetido")
datas = [e["data"] for e in r["exames"]] + [t["data"] for t in r["turmas"]]
checar(all(d.weekday() < 5 for d in datas), "todas as datas caem de segunda a sexta")
checar(all(d > HOJE for d in datas), "nenhuma data no passado")
checar(all(t["data"] <= HOJE + dt.timedelta(days=v.PRAZO_TURMA + 2) for t in r["turmas"] if t["urgente"]),
       "turma urgente marcada em até uma semana e pouco")
checar(all(e["data"] < e["validade"] for e in r["exames"] if e["validade"] > HOJE + dt.timedelta(days=v.ANTECEDENCIA_ASO + 3)),
       "exame marcado antes do vencimento quando ainda dá tempo")
custo = len(r["exames"]) * v.PRECO["ASO"] + sum(v.PRECO[t["nr"]] * len(t["participantes"]) for t in r["turmas"])
checar(abs(custo - k["custo_90"]) < .01, f"custo previsto = {v.brl(custo)}")

print("4. Arquivo de agenda (.ics) e painel")
with tempfile.TemporaryDirectory() as tmp:
    ics = Path(tmp) / "a.ics"
    n = v.gerar_ics(ics, r)
    bruto = ics.read_bytes()
    texto = bruto.decode("utf-8")
    checar(n == len(r["exames"]) + len(r["turmas"]) == texto.count("BEGIN:VEVENT") == texto.count("DTSTART;VALUE=DATE:"),
           f"{n} eventos, um por exame e por turma")
    checar(bruto.count(b"\n") == bruto.count(b"\r\n"), "linhas terminam em CRLF, como pede o formato")
    checar(texto.startswith("BEGIN:VCALENDAR") and texto.rstrip().endswith("END:VCALENDAR"), "calendário abre e fecha")
    painel = Path(tmp) / "p.html"
    v.gerar_painel(painel, r)
    html = painel.read_text(encoding="utf-8")
    checar("__DADOS__" not in html and "__LOGO__" not in html and "<svg class=\"logo\"" in html,
           "painel com dados e logo embutidos")

print("5. Data futura sem renovações")
r2 = v.executar("2027-03-01")
checar(r2["k"]["aso_atrasado"] >= k["aso_atrasado"] and r2["k"]["nr_vencidas"] >= k["nr_vencidas"],
       f"em 01/03/2027: {r2['k']['aso_atrasado']} ASO e {r2['k']['nr_vencidas']} NR vencidos (antes {k['aso_atrasado']} e {k['nr_vencidas']})")

print("\nTODOS OS TESTES PASSARAM" if ok else "\nHÁ TESTES FALHANDO")
sys.exit(0 if ok else 1)
