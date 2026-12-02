#!/usr/bin/env python3
"""
Testes da conciliação bancária.

1. Pendências batem com o gabarito da base (sem título, duplicidades, crédito em trânsito).
2. Cada lançamento foi casado com o título CERTO. A base guarda no extrato o documento
   verdadeiro de cada pagamento e o nosso número de cada boleto; o script não usa
   essa informação, só o teste, para conferir.
3. Rodando só com o arquivo OFX de novembro, o resultado é o mesmo do extrato completo.

Uso: python testar_conciliacao.py
"""
import json
import re
import sqlite3
import sys

import conciliar as cc

ok = True


def checar(cond, msg):
    global ok
    print(("  OK    " if cond else "  FALHA ") + msg)
    ok &= bool(cond)


r = cc.executar()
arm = json.loads((cc.BASE / "_armadilhas.json").read_text(encoding="utf-8"))

print("1. Gabarito")
esperado_sem = {(m.group(1), round(float(m.group(2)), 2)) for a in arm
                if (m := re.search(r"extrato: .* em (\d{4}-\d\d-\d\d) – .* – R\$ (-?\d+\.\d\d)", a))}
achado_sem = {(l["data"].isoformat(), round(l["valor"], 2)) for l in r["extrato"] if l["status"] == "Sem título"}
checar(achado_sem == esperado_sem, f"lançamentos sem título: {len(achado_sem)} achados, {len(esperado_sem)} no gabarito")

esperado_dup = {(m.group(1), m.group(2)) for a in arm if (m := re.search(r"(CP\d+) é o mesmo documento de (CP\d+)", a))}
achado_dup = {(d["duplicado"], d["primeiro"]) for d in r["pagar"]["duplicidades"]}
checar(achado_dup == esperado_dup, f"pagamentos em duplicidade: {sorted(achado_dup)}")

esperado_tr = {m.group(1) for a in arm if (m := re.search(r"(CR\d+) pago em .*fora do extrato", a))}
achado_tr = {t["id"] for t in r["sem_banco"] if t["motivo"].startswith("Crédito em trânsito")}
checar(achado_tr == esperado_tr, f"créditos em trânsito: {sorted(achado_tr)}")
checar(len(r["sem_banco"]) == len(achado_tr), "nenhum outro título ficou sem movimento no banco")

con = sqlite3.connect(cc.BASE / "metalurgica_modelo.sqlite")
venc_base = {x[0] for x in con.execute("select titulo_id from contas_pagar where status = 'Vencido'")}
checar({v["titulo_id"] for v in r["pagar"]["vencidos"]} == venc_base, f"vencidos sem pagamento: {sorted(venc_base)}")
checar(all(cc.ENCARGO.match(l["historico"]) for l in r["extrato"] if l["status"] == "Encargo bancário"),
       "só tarifa, juros e IOF foram tratados como encargo")

print("2. Cada lançamento casou com o título certo")
errados, conferidos = [], 0
for l in r["extrato"]:
    t = l["titulo"]
    if not t:
        continue
    if t["lado"] == "Pagar":
        conferidos += 1
        if l["documento"] != t["documento"][:30]:
            errados.append((l["id"], l["historico"], t["id"]))
    elif t["nosso_numero"]:
        conferidos += 1
        if l["documento"] != t["nosso_numero"]:
            errados.append((l["id"], l["historico"], t["id"]))
checar(conferidos > 900 and not errados, f"{conferidos} vínculos conferidos, {len(errados)} errados {errados[:3]}")
checar(r["k"]["conciliados"] + r["k"]["sem_titulo"] + sum(1 for l in r["extrato"] if l["status"] in
       ("Encargo bancário", "Operação bancária")) == len(r["extrato"]), "todo lançamento recebeu um status")

print("3. Extrato OFX de novembro/2026")
ofx = cc.executar(cc.BASE / "extrato_2026-11.ofx")
# o OFX não guarda espaços no fim do histórico, por isso a comparação usa strip()
nov = {(l["data"], l["historico"].strip(), l["valor"]): (l["status"], l["titulo"]["id"] if l["titulo"] else None)
       for l in r["extrato"] if l["data"].strftime("%Y-%m") == "2026-11"}
so_ofx = {(l["data"], l["historico"].strip(), l["valor"]): (l["status"], l["titulo"]["id"] if l["titulo"] else None)
          for l in ofx["extrato"]}
checar(len(so_ofx) == len(nov) and so_ofx == nov, f"{len(so_ofx)} lançamentos do OFX com o mesmo resultado")
checar(abs(ofx["saldo_final"] - r["saldo_final"]) < .01, "saldo final do OFX igual ao do extrato")

print("\nTODOS OS TESTES PASSARAM" if ok else "\nHÁ TESTES FALHANDO")
sys.exit(0 if ok else 1)
