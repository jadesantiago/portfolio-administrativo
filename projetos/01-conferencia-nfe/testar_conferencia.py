#!/usr/bin/env python3
"""
Testes da conferência de NF-e.

1. Confere o resultado com o gabarito da base: toda nota com armadilha precisa
   ser pega e nenhuma nota limpa pode ser bloqueada.
2. As parcelas geradas para o contas a pagar precisam bater com o contas a pagar da base.
3. XML adulterado, duplicado ou corrompido precisa ser barrado.

Uso: python testar_conferencia.py
"""
import json
import re
import shutil
import sqlite3
import sys
import tempfile
from collections import defaultdict
from pathlib import Path

import conferir_nfe as cf

ok = True


def checar(condicao, mensagem):
    global ok
    print(("  OK    " if condicao else "  FALHA ") + mensagem)
    ok &= bool(condicao)


def rodar(pasta):
    ref = cf.Referencia(cf.BASE)
    vistas, saida, ilegiveis = {}, [], []
    for arq in sorted(Path(pasta).glob("*.xml")):
        try:
            nf = cf.ler_nfe(arq)
        except Exception:
            ilegiveis.append(arq.name)
            continue
        status, oc, linhas, forn = cf.conferir(nf, ref, vistas)
        saida.append({"nf": nf, "status": status, "tipos": {o["tipo"] for o in oc}, "forn": forn})
    return saida, ilegiveis


# --------------------------------------------------------------------------- #
print("1. Gabarito da base")
notas, _ = rodar(cf.BASE / "xml_nfe_entrada")
por_pedido = {n["nf"]["pedido"]: n for n in notas}
armadilhas = json.loads((cf.BASE / "_armadilhas.json").read_text(encoding="utf-8"))
esperado = {}
for a in armadilhas:
    m = re.search(r"pedido (PC-\d+-\d+): (.+)\.$", a)
    if a.startswith("nf_entrada") and m:
        esperado[m.group(1)] = {"preço unitário acima do pedido": "Preço acima do pedido",
                                "quantidade faturada diferente da pedida": "Quantidade",
                                "item cobrado que não estava no pedido": "Item fora do pedido"}[m.group(2)]
    m = re.search(r"(PC-\d+-\d+) recebido parcialmente", a)
    if m:
        esperado[m.group(1)] = "Quantidade abaixo do pedido"

for ped, tipo in sorted(esperado.items()):
    n = por_pedido.get(ped)
    achou = n and n["status"] != "Liberada" and any(t.startswith(tipo) for t in n["tipos"])
    checar(achou, f"{ped}: esperado '{tipo}', obtido {n['status'] if n else 'nota não lida'} {sorted(n['tipos']) if n else ''}")
falsos = [n for n in notas if n["status"] != "Liberada" and n["nf"]["pedido"] not in esperado]
checar(not falsos, f"nenhuma nota limpa foi barrada ({len(falsos)} falsos positivos)")

# --------------------------------------------------------------------------- #
print("2. Parcelas batem com o contas a pagar da base")
con = sqlite3.connect(cf.BASE / "metalurgica_modelo.sqlite")
base = {(r[0], r[1]): (r[2], round(r[3], 2)) for r in con.execute(
    "select fornecedor_id, documento, data_vencimento, valor from contas_pagar where origem = 'NF-e de entrada'")}
geradas = [p for n in notas if n["status"] != "Bloqueada" for p in cf.parcelas(n["nf"], n["forn"])]
erradas = [p for p in geradas
           if base.get((p["fornecedor_id"], p["documento"])) != (p["data_vencimento"], round(p["valor"], 2))]
checar(geradas and not erradas, f"{len(geradas)} parcelas geradas, {len(erradas)} diferentes da base")

# --------------------------------------------------------------------------- #
print("3. Arquivos com problema")
limpos = [n["nf"]["arquivo"] for n in notas if n["status"] == "Liberada"][:4]
with tempfile.TemporaryDirectory() as tmp:
    tmp = Path(tmp)
    origem = cf.BASE / "xml_nfe_entrada"
    for a in limpos:
        shutil.copy(origem / a, tmp / a)
    # a) a mesma nota salva duas vezes com outro nome
    shutil.copy(origem / limpos[0], tmp / "zz_copia_da_mesma_nota.xml")
    # b) chave com um dígito trocado
    t = (tmp / limpos[1]).read_text(encoding="utf-8")
    ch = re.search(r'Id="NFe(\d{44})"', t).group(1)
    novo = ch[:30] + str((int(ch[30]) + 1) % 10) + ch[31:]
    (tmp / limpos[1]).write_text(t.replace(ch, novo), encoding="utf-8")
    # c) preço unitário alterado sem refazer o total do item
    t = (tmp / limpos[2]).read_text(encoding="utf-8")
    (tmp / limpos[2]).write_text(re.sub(r"<vUnCom>([\d.]+)</vUnCom>",
                                        lambda m: f"<vUnCom>{float(m.group(1)) * 1.2:.10f}</vUnCom>", t, count=1),
                                 encoding="utf-8")
    # d) arquivo corrompido
    (tmp / "zz_corrompido.xml").write_text("<nfeProc><NFe>cortado no meio", encoding="utf-8")

    res, ilegiveis = rodar(tmp)
    st = defaultdict(set)
    for n in res:
        st[n["nf"]["arquivo"]] |= n["tipos"]
    checar("Nota duplicada" in st["zz_copia_da_mesma_nota.xml"], "cópia da mesma nota é bloqueada como duplicada")
    checar("Chave de acesso inválida" in st[limpos[1]], "chave com dígito trocado é bloqueada")
    checar({"Totais não batem", "Preço acima do pedido"} <= st[limpos[2]],
           "preço alterado é pego pelos totais e pelo pedido")
    checar(not st[limpos[3]], "nota intacta continua liberada")
    checar(ilegiveis == ["zz_corrompido.xml"], "arquivo corrompido é listado como ilegível, sem derrubar o processo")

print("\nTODOS OS TESTES PASSARAM" if ok else "\nHÁ TESTES FALHANDO")
sys.exit(0 if ok else 1)
