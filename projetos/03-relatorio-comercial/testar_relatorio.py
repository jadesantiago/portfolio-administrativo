#!/usr/bin/env python3
"""
Testes do relatório comercial.

1. Os totais conferem com uma consulta SQL independente (feita aqui, não no gerador).
2. Os cortes fecham: soma por linha, por vendedor, por estado e por mês = faturamento total.
3. Os números citados no texto são os números calculados.
4. O relatório é gerado sem erro para todos os meses da base (jan/2025 a nov/2026).

Uso: python testar_relatorio.py
"""
import re
import sqlite3
import sys

import gerar_relatorio as gr

ok = True


def checar(cond, msg):
    global ok
    print(("  OK    " if cond else "  FALHA ") + msg)
    ok &= bool(cond)


perto = lambda a, b: abs(a - b) < 0.05
con = sqlite3.connect(gr.BASE / "metalurgica_modelo.sqlite")
sql = lambda s, *a: con.execute(s, a).fetchone()[0] or 0

print("1. Totais x consulta independente (nov/2026)")
R = gr.analisar("2026-11")
T = gr.escrever(R)
checar(perto(R["fat"], sql("select sum(valor_total_nf) from nf_saida where data_emissao between '2026-01-01' and '2026-11-30'")),
       f"faturamento 2026 = {gr.brl(R['fat'])}")
checar(perto(R["fat_ant"], sql("select sum(valor_total_nf) from nf_saida where data_emissao between '2025-01-01' and '2025-11-30'")),
       f"faturamento 2025 (mesmo período) = {gr.brl(R['fat_ant'])}")
checar(perto(R["carteira"], sql("select sum(valor_total) from pedidos_venda where status in ('Em produção', 'Aguardando aprovação de crédito')")),
       f"carteira = pedidos em produção ou aguardando crédito ({gr.brl(R['carteira'])})")
checar(perto(R["cancelados"]["valor"], sql("select sum(valor_total) from pedidos_venda where status = 'Cancelado' and data_pedido >= '2026-01-01'")),
       "cancelados no ano")

print("2. Os cortes fecham com o total")
checar(perto(sum(l["fat"] for l in R["linhas"]), R["fat"]), "soma das linhas de produto")
checar(perto(sum(v["fat"] for v in R["vendedores"]), R["fat"]), "soma dos vendedores")
checar(perto(sum(u[1] for u in R["ufs"]), R["fat"]), "soma dos estados")
checar(perto(sum(m[1] for m in R["mensal"]), R["fat"]) and perto(sum(m[2] for m in R["mensal"]), R["fat_ant"]), "soma dos meses")
checar(abs(sum(l["part"] for l in R["linhas"]) - 100) < .01, "participações somam 100%")
checar(sum(p["pedidos"] for p in R["prazo"]) == R["notas_qtd"], "todo pedido faturado entra na análise de prazo")

print("3. O texto cita os números calculados")
texto = " ".join(T["resumo"]) + " ".join(T[k] for k in ("faturamento", "linhas", "prazo", "carteira", "vendedores", "clientes", "funil"))
for rot, valor in [("faturamento", gr.mi(R["fat"])), ("ano anterior", gr.mi(R["fat_ant"])), ("variação", gr.pct(abs(R["var"]))),
                   ("no prazo", gr.pct(R["no_prazo_geral"])), ("top 10", gr.pct(R["top10_part"])), ("carteira", gr.mi(R["carteira"])),
                   ("funil ativo", gr.mi(R["pipeline"])), ("conversão", gr.pct(R["conversao_geral"]))]:
    checar(valor in texto, f"{rot}: {valor}")
checar(not re.search(r"\b(None|nan|inf)\b", texto), "nenhum valor vazio no texto")

print("4. Todos os meses da base")
falhas = []
for ano, ultimo in ((2025, 12), (2026, 11)):
    for m in range(1, ultimo + 1):
        try:
            r = gr.analisar(f"{ano}-{m:02d}")
            gr.montar_html(r, gr.escrever(r))
        except Exception as ex:
            falhas.append(f"{ano}-{m:02d}: {type(ex).__name__}: {ex}")
checar(not falhas, f"23 meses gerados {falhas[:3]}")

print("\nTODOS OS TESTES PASSARAM" if ok else "\nHÁ TESTES FALHANDO")
sys.exit(0 if ok else 1)
