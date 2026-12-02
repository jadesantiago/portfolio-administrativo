#!/usr/bin/env python3
"""
Conferência automática de NF-e de entrada contra os pedidos de compra.

Lê todos os XML de uma pasta, extrai cabeçalho e itens, confere cada nota
com o cadastro de fornecedores e com o pedido de compra e gera:

  saida/conferencia_nfe_<data>.xlsx   planilha com Resumo, Notas, Itens e Divergências
  saida/titulos_a_lancar.csv          parcelas das notas liberadas, prontas para o contas a pagar

Uso:
    python conferir_nfe.py                      -> XML da base fictícia
    python conferir_nfe.py --pasta <pasta_xml>  -> outra pasta de XML
"""
import argparse
import csv
import datetime as dt
import json
import sqlite3
import time
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parents[1] / "base-de-dados" / "dados"
NS = {"n": "http://www.portalfiscal.inf.br/nfe"}
TOLERANCIA_PRECO = 0.005        # 0,5% de diferença de preço é aceita (arredondamento)
DIAS_COND = {"28 dias": [28], "28/56 dias": [28, 56], "30/60/90 dias": [30, 60, 90], "À vista": [0]}

BLOQUEIA, ALERTA = "Bloqueia", "Alerta"


# --------------------------------------------------------------------------- #
# leitura do XML
# --------------------------------------------------------------------------- #
def _txt(el, caminho, padrao=None):
    v = el.findtext(caminho, namespaces=NS)
    return v.strip() if v is not None else padrao


def _num(el, caminho):
    v = _txt(el, caminho)
    return float(v) if v not in (None, "") else 0.0


def ler_nfe(arquivo):
    """Devolve um dicionário com o cabeçalho e os itens da NF-e."""
    raiz = ET.parse(arquivo).getroot()
    inf = raiz.find(".//n:infNFe", NS)
    if inf is None:
        raise ValueError("arquivo não tem a tag infNFe")
    ide, emit, dest = inf.find("n:ide", NS), inf.find("n:emit", NS), inf.find("n:dest", NS)
    tot = inf.find("n:total/n:ICMSTot", NS)
    itens = []
    for det in inf.findall("n:det", NS):
        p = det.find("n:prod", NS)
        itens.append({
            "item": int(det.get("nItem")),
            "codigo_fornecedor": _txt(p, "n:cProd"),
            "descricao": _txt(p, "n:xProd"),
            "ncm": _txt(p, "n:NCM"),
            "cfop": _txt(p, "n:CFOP"),
            "unidade": _txt(p, "n:uCom"),
            "quantidade": _num(p, "n:qCom"),
            "valor_unitario": _num(p, "n:vUnCom"),
            "valor_total": _num(p, "n:vProd"),
        })
    return {
        "arquivo": Path(arquivo).name,
        "chave": (inf.get("Id") or "").removeprefix("NFe"),
        "chave_protocolo": _txt(raiz, ".//n:protNFe/n:infProt/n:chNFe"),
        "status_sefaz": _txt(raiz, ".//n:protNFe/n:infProt/n:cStat"),
        "uf_codigo": _txt(ide, "n:cUF"),
        "numero": int(_txt(ide, "n:nNF")),
        "serie": int(_txt(ide, "n:serie")),
        "emissao": dt.date.fromisoformat(_txt(ide, "n:dhEmi")[:10]),
        "pedido": _txt(ide, "n:xPed"),
        "emit_cnpj": _txt(emit, "n:CNPJ"),
        "emit_nome": _txt(emit, "n:xNome"),
        "emit_uf": _txt(emit, "n:enderEmit/n:UF"),
        "dest_cnpj": _txt(dest, "n:CNPJ"),
        "v_prod": _num(tot, "n:vProd"),
        "v_ipi": _num(tot, "n:vIPI"),
        "v_frete": _num(tot, "n:vFrete"),
        "v_icms": _num(tot, "n:vICMS"),
        "v_nf": _num(tot, "n:vNF"),
        "itens": itens,
    }


def chave_valida(chave):
    if len(chave) != 44 or not chave.isdigit():
        return False
    pesos = [2, 3, 4, 5, 6, 7, 8, 9]
    s = sum(int(d) * pesos[i % 8] for i, d in enumerate(reversed(chave[:43])))
    r = s % 11
    return int(chave[43]) == (0 if r < 2 else 11 - r)


def digitos(s):
    return "".join(c for c in (s or "") if c.isdigit())


# --------------------------------------------------------------------------- #
# dados de referência (o "ERP" da empresa)
# --------------------------------------------------------------------------- #
class Referencia:
    def __init__(self, base):
        con = sqlite3.connect(base / "metalurgica_modelo.sqlite")
        con.row_factory = sqlite3.Row
        self.empresa_cnpj = digitos(json.loads((base / "empresa.json").read_text(encoding="utf-8"))["cnpj"])
        self.fornecedor = {digitos(r["cnpj"]): dict(r) for r in con.execute(
            "select * from fornecedores where cnpj is not null")}
        self.pedido = {r["numero_pedido"]: dict(r) for r in con.execute("select * from pedidos_compra")}
        self.itens_pedido = defaultdict(dict)
        for r in con.execute("select * from itens_pedido_compra"):
            self.itens_pedido[r["numero_pedido"]][r["material_codigo"]] = dict(r)
        self.de_para = {(r["fornecedor_id"], r["codigo_produto_fornecedor"]): r["material_codigo"]
                        for r in con.execute("select * from de_para_fornecedor_material")}
        self.material = {r["material_codigo"]: dict(r) for r in con.execute("select * from materiais_estoque")}
        con.close()


# --------------------------------------------------------------------------- #
# conferência
# --------------------------------------------------------------------------- #
def conferir(nf, ref, chaves_vistas):
    oc = []   # ocorrências: (gravidade, tipo, item, descrição, impacto R$)

    def add(grav, tipo, desc, item=None, impacto=0.0):
        oc.append({"gravidade": grav, "tipo": tipo, "item": item, "descricao": desc,
                   "impacto": round(impacto, 2)})

    # 1. documento
    if not chave_valida(nf["chave"]):
        add(BLOQUEIA, "Chave de acesso inválida", f"Dígito verificador da chave {nf['chave']} não confere.")
    elif nf["chave"][6:20] != nf["emit_cnpj"] or int(nf["chave"][25:34]) != nf["numero"]:
        add(BLOQUEIA, "Chave de acesso inválida", "CNPJ ou número dentro da chave não batem com a nota.")
    if nf["chave_protocolo"] != nf["chave"] or nf["status_sefaz"] != "100":
        add(BLOQUEIA, "Nota sem autorização", "Protocolo de autorização ausente ou diferente da chave.")
    if nf["chave"] in chaves_vistas:
        add(BLOQUEIA, "Nota duplicada", f"Mesma chave já lida no arquivo {chaves_vistas[nf['chave']]}.")
    chaves_vistas.setdefault(nf["chave"], nf["arquivo"])
    if nf["dest_cnpj"] != ref.empresa_cnpj:
        add(BLOQUEIA, "Destinatário errado", f"Nota emitida para o CNPJ {nf['dest_cnpj']}, não para a empresa.")

    # 2. fornecedor
    forn = ref.fornecedor.get(nf["emit_cnpj"])
    if not forn:
        add(BLOQUEIA, "Fornecedor não cadastrado", f"CNPJ {nf['emit_cnpj']} ({nf['emit_nome']}) não está no cadastro.")

    # 3. totais
    soma = round(sum(i["valor_total"] for i in nf["itens"]), 2)
    if abs(soma - nf["v_prod"]) > 0.05:
        add(BLOQUEIA, "Totais não batem", f"Soma dos itens R$ {soma:,.2f} ≠ total de produtos R$ {nf['v_prod']:,.2f}.")
    if abs(nf["v_prod"] + nf["v_ipi"] + nf["v_frete"] - nf["v_nf"]) > 0.05:
        add(BLOQUEIA, "Totais não batem", "Produtos + IPI + frete não resultam no valor total da nota.")
    for i in nf["itens"]:
        if abs(i["quantidade"] * i["valor_unitario"] - i["valor_total"]) > 0.05:
            add(BLOQUEIA, "Totais não batem", "Quantidade × valor unitário ≠ valor do item.", i["item"])

    # 4. pedido de compra
    linhas = []
    ped = ref.pedido.get(nf["pedido"])
    if not nf["pedido"]:
        add(BLOQUEIA, "Nota sem pedido", "A nota não informa o número do pedido de compra (tag xPed).")
    elif not ped:
        add(BLOQUEIA, "Pedido não encontrado", f"Pedido {nf['pedido']} não existe.")
    elif forn and ped["fornecedor_id"] != forn["fornecedor_id"]:
        add(BLOQUEIA, "Pedido de outro fornecedor", f"Pedido {nf['pedido']} foi feito a outro fornecedor.")
        ped = None
    itens_ped = dict(ref.itens_pedido.get(nf["pedido"], {})) if ped else {}

    for i in nf["itens"]:
        mat = ref.de_para.get((forn["fornecedor_id"], i["codigo_fornecedor"])) if forn else None
        p = itens_ped.pop(mat, None) if mat else None
        linha = {**i, "material": mat, "material_descricao": ref.material.get(mat, {}).get("descricao"),
                 "qtd_pedido": p["quantidade"] if p else None, "preco_pedido": p["preco_unitario"] if p else None,
                 "situacao": "OK"}
        if forn and not mat:
            add(BLOQUEIA, "Código sem de-para",
                f"Código {i['codigo_fornecedor']} ({i['descricao']}) não tem material interno correspondente.",
                i["item"])
            linha["situacao"] = "Sem de-para"
        elif ped and not p:
            add(BLOQUEIA, "Item fora do pedido", f"{i['descricao']} foi cobrado, mas não estava no pedido.",
                i["item"], i["valor_total"])
            linha["situacao"] = "Fora do pedido"
        elif p:
            if i["quantidade"] > p["quantidade"] + 1e-6:
                a_mais = (i["quantidade"] - p["quantidade"]) * i["valor_unitario"]
                add(BLOQUEIA, "Quantidade acima do pedido",
                    f"{i['descricao']}: faturado {i['quantidade']:g} {i['unidade']}, pedido {p['quantidade']:g}.",
                    i["item"], a_mais)
                linha["situacao"] = "Qtd. acima"
            elif i["quantidade"] < p["quantidade"] - 1e-6:
                add(ALERTA, "Quantidade abaixo do pedido",
                    f"{i['descricao']}: faturado {i['quantidade']:g} {i['unidade']}, pedido {p['quantidade']:g}. "
                    "Confirmar se é entrega parcial e manter o saldo em aberto.", i["item"])
                linha["situacao"] = "Qtd. abaixo"
            dif = (i["valor_unitario"] - p["preco_unitario"]) / p["preco_unitario"]
            if dif > TOLERANCIA_PRECO:
                add(BLOQUEIA, "Preço acima do pedido",
                    f"{i['descricao']}: R$ {i['valor_unitario']:,.4f} na nota, R$ {p['preco_unitario']:,.4f} "
                    f"no pedido (+{dif:.1%}).", i["item"],
                    (i["valor_unitario"] - p["preco_unitario"]) * i["quantidade"])
                linha["situacao"] = "Preço acima"
            elif dif < -TOLERANCIA_PRECO:
                add(ALERTA, "Preço abaixo do pedido",
                    f"{i['descricao']}: preço {abs(dif):.1%} menor que o pedido.", i["item"])
        linhas.append(linha)
    for mat, p in itens_ped.items():
        add(ALERTA, "Item do pedido não faturado",
            f"{p['descricao']} ({p['quantidade']:g} {p['unidade']}) está no pedido e não veio na nota.")

    if any(o["gravidade"] == BLOQUEIA for o in oc):
        status = "Bloqueada"
    elif oc:
        status = "Liberada com alerta"
    else:
        status = "Liberada"
    return status, oc, linhas, forn


def centavos(x):
    """Arredonda meio centavo para cima, como no financeiro (round() do Python arredonda para o par)."""
    return float(Decimal(str(x)).quantize(Decimal("0.01"), ROUND_HALF_UP))


def parcelas(nf, forn):
    prazos = DIAS_COND.get(forn["condicao_pagamento"], [28])
    acum, saida = 0.0, []
    for k, d in enumerate(prazos, 1):
        v = centavos(nf["v_nf"] / len(prazos)) if k < len(prazos) else centavos(nf["v_nf"] - acum)
        acum = centavos(acum + v)
        venc = nf["emissao"] + dt.timedelta(days=d)
        while venc.weekday() >= 5:
            venc += dt.timedelta(days=1)
        saida.append({"fornecedor_id": forn["fornecedor_id"], "fornecedor": forn["razao_social"],
                      "documento": f"NF {nf['numero']} parc. {k}/{len(prazos)}", "chave_nfe": nf["chave"],
                      "data_emissao": nf["emissao"].isoformat(), "data_vencimento": venc.isoformat(),
                      "valor": v, "categoria": "Matéria-prima e insumos", "centro_custo": "Produção"})
    return saida


# --------------------------------------------------------------------------- #
# planilha
# --------------------------------------------------------------------------- #
VERDE, AMARELO, VERMELHO = "D8EBDD", "FFF1C2", "F8D3CF"
COR_STATUS = {"Liberada": VERDE, "Liberada com alerta": AMARELO, "Bloqueada": VERMELHO}
MOEDA = 'R$ #,##0.00;[Red]-R$ #,##0.00'


def aba(wb, titulo, colunas, linhas, formatos=None, cor_por=None):
    ws = wb.create_sheet(titulo)
    ws.append(colunas)
    for l in linhas:
        ws.append(l)
    cab = PatternFill("solid", fgColor="1F5130")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = cab
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for i, col in enumerate(colunas, 1):
        larg = max([len(str(col))] + [len(str(l[i - 1] or "")) for l in linhas[:300]])
        ws.column_dimensions[get_column_letter(i)].width = min(60, max(10, larg + 2))
        fmt = (formatos or {}).get(col)
        if fmt:
            for (cel,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                cel.number_format = fmt
    if cor_por is not None:
        for linha in ws.iter_rows(min_row=2):
            cor = COR_STATUS.get(linha[cor_por].value) or {BLOQUEIA: VERMELHO, ALERTA: AMARELO}.get(
                linha[cor_por].value)
            if cor:
                linha[cor_por].fill = PatternFill("solid", fgColor=cor)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def gerar_planilha(destino, notas, segundos, pasta):
    wb = Workbook()
    wb.remove(wb.active)
    st = Counter(n["status"] for n in notas)
    tipos = Counter(o["tipo"] for n in notas for o in n["ocorrencias"])
    impacto = sum(o["impacto"] for n in notas for o in n["ocorrencias"])
    ws = wb.create_sheet("Resumo")
    ws["A1"] = "Conferência de NF-e de entrada"
    ws["A1"].font = Font(bold=True, size=14, color="1F5130")
    ws["A2"] = f"Gerado em {dt.datetime.now():%d/%m/%Y %H:%M} a partir de {pasta}"
    ws["A2"].font = Font(italic=True, color="666666")
    linhas = [
        ("Notas lidas", len(notas), None),
        ("Liberadas", st["Liberada"], VERDE),
        ("Liberadas com alerta", st["Liberada com alerta"], AMARELO),
        ("Bloqueadas", st["Bloqueada"], VERMELHO),
        ("Valor total das notas", sum(n["nf"]["v_nf"] for n in notas), None),
        ("Valor bloqueado", sum(n["nf"]["v_nf"] for n in notas if n["status"] == "Bloqueada"), None),
        ("Cobrado a mais nas divergências", impacto, None),
        ("Tempo de processamento (s)", round(segundos, 2), None),
    ]
    for k, (rot, v, cor) in enumerate(linhas, 4):
        ws.cell(k, 1, rot).font = Font(bold=True)
        c = ws.cell(k, 2, v)
        if isinstance(v, float) and "Tempo" not in rot:
            c.number_format = MOEDA
        if cor:
            c.fill = PatternFill("solid", fgColor=cor)
    k = 4 + len(linhas) + 1
    ws.cell(k, 1, "Ocorrências por tipo").font = Font(bold=True, color="1F5130")
    for j, (t, q) in enumerate(tipos.most_common(), k + 1):
        ws.cell(j, 1, t)
        ws.cell(j, 2, q)
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 20

    aba(wb, "Divergências",
        ["Status da nota", "Gravidade", "Tipo", "NF", "Fornecedor", "Pedido", "Item", "Descrição",
         "Cobrado a mais", "Emissão"],
        [[n["status"], o["gravidade"], o["tipo"], n["nf"]["numero"], n["nf"]["emit_nome"], n["nf"]["pedido"],
          o["item"], o["descricao"], o["impacto"] or None, n["nf"]["emissao"]]
         for n in notas for o in n["ocorrencias"]],
        {"Cobrado a mais": MOEDA, "Emissão": "DD/MM/YYYY"}, cor_por=1)
    aba(wb, "Notas",
        ["Status", "NF", "Série", "Emissão", "Fornecedor", "CNPJ", "UF", "Pedido", "Itens", "Produtos", "IPI",
         "Frete", "ICMS", "Total da NF", "Ocorrências", "Chave de acesso", "Arquivo"],
        [[n["status"], n["nf"]["numero"], n["nf"]["serie"], n["nf"]["emissao"], n["nf"]["emit_nome"],
          n["nf"]["emit_cnpj"], n["nf"]["emit_uf"], n["nf"]["pedido"], len(n["nf"]["itens"]), n["nf"]["v_prod"],
          n["nf"]["v_ipi"], n["nf"]["v_frete"], n["nf"]["v_icms"], n["nf"]["v_nf"], len(n["ocorrencias"]),
          n["nf"]["chave"], n["nf"]["arquivo"]] for n in notas],
        {c: MOEDA for c in ("Produtos", "IPI", "Frete", "ICMS", "Total da NF")} | {"Emissão": "DD/MM/YYYY"},
        cor_por=0)
    aba(wb, "Itens",
        ["NF", "Fornecedor", "Item", "Código fornecedor", "Descrição na nota", "Material", "Descrição interna",
         "NCM", "Un.", "Qtd. nota", "Qtd. pedido", "Preço nota", "Preço pedido", "Valor", "Situação"],
        [[n["nf"]["numero"], n["nf"]["emit_nome"], l["item"], l["codigo_fornecedor"], l["descricao"], l["material"],
          l["material_descricao"], l["ncm"], l["unidade"], l["quantidade"], l["qtd_pedido"], l["valor_unitario"],
          l["preco_pedido"], l["valor_total"], l["situacao"]] for n in notas for l in n["linhas"]],
        {"Preço nota": 'R$ #,##0.0000', "Preço pedido": 'R$ #,##0.0000', "Valor": MOEDA})
    wb.save(destino)


def gerar_painel(destino, notas, segundos):
    """Grava o painel visual (HTML único, abre em qualquer navegador) com os resultados embutidos."""
    st = Counter(n["status"] for n in notas)
    ordem = {"Bloqueada": 0, "Liberada com alerta": 1, "Liberada": 2}
    dados = {
        "gerado_em": f"{dt.datetime.now():%d/%m/%Y %H:%M}",
        "resumo": {
            "notas": len(notas), "liberadas": st["Liberada"], "alerta": st["Liberada com alerta"],
            "bloqueadas": st["Bloqueada"], "segundos": round(segundos, 2),
            "valor_bloqueado": round(sum(n["nf"]["v_nf"] for n in notas if n["status"] == "Bloqueada"), 2),
            "cobrado_a_mais": round(sum(o["impacto"] for n in notas for o in n["ocorrencias"]), 2),
        },
        "tipos": Counter(o["tipo"] for n in notas for o in n["ocorrencias"]).most_common(),
        "notas": [{
            "numero": n["nf"]["numero"], "serie": n["nf"]["serie"], "emissao": n["nf"]["emissao"].isoformat(),
            "fornecedor": n["nf"]["emit_nome"], "cnpj": n["nf"]["emit_cnpj"], "pedido": n["nf"]["pedido"],
            "chave": n["nf"]["chave"], "status": n["status"], "v_prod": n["nf"]["v_prod"],
            "v_ipi": n["nf"]["v_ipi"], "v_frete": n["nf"]["v_frete"], "v_nf": n["nf"]["v_nf"],
            "ocorrencias": n["ocorrencias"],
            "itens": [{k: l[k] for k in ("item", "codigo_fornecedor", "descricao", "material", "material_descricao",
                                         "unidade", "quantidade", "qtd_pedido", "valor_unitario", "preco_pedido",
                                         "valor_total")} for l in n["linhas"]],
        } for n in sorted(notas, key=lambda n: (ordem[n["status"]], -n["nf"]["v_nf"]))],
    }
    js = json.dumps(dados, ensure_ascii=False).replace("</", "<\\/")
    modelo = (AQUI / "painel_modelo.html").read_text(encoding="utf-8")
    destino.write_text(modelo.replace("/*__DADOS__*/null", js), encoding="utf-8")


# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(description="Confere NF-e de entrada contra os pedidos de compra.")
    ap.add_argument("--pasta", type=Path, default=BASE / "xml_nfe_entrada", help="pasta com os XML")
    ap.add_argument("--saida", type=Path, default=AQUI / "saida", help="pasta dos relatórios")
    args = ap.parse_args()

    inicio = time.perf_counter()
    ref = Referencia(BASE)
    notas, ilegiveis, vistas = [], [], {}
    for arq in sorted(args.pasta.glob("*.xml")):
        try:
            nf = ler_nfe(arq)
        except (ET.ParseError, ValueError, TypeError, AttributeError) as e:
            ilegiveis.append((arq.name, str(e)))
            continue
        status, oc, linhas, forn = conferir(nf, ref, vistas)
        notas.append({"nf": nf, "status": status, "ocorrencias": oc, "linhas": linhas, "forn": forn})
    notas.sort(key=lambda n: (n["nf"]["emissao"], n["nf"]["numero"]))
    segundos = time.perf_counter() - inicio

    args.saida.mkdir(parents=True, exist_ok=True)
    planilha = args.saida / f"conferencia_nfe_{dt.date.today():%Y-%m-%d}.xlsx"
    gerar_planilha(planilha, notas, segundos, args.pasta)
    painel = args.saida / "painel.html"
    gerar_painel(painel, notas, segundos)

    titulos = [p for n in notas if n["status"] != "Bloqueada" for p in parcelas(n["nf"], n["forn"])]
    with open(args.saida / "titulos_a_lancar.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=list(titulos[0].keys()) if titulos else ["documento"])
        w.writeheader()
        w.writerows(titulos)

    st = Counter(n["status"] for n in notas)
    print(f"{len(notas)} notas conferidas em {segundos:.2f} s")
    for s in ("Liberada", "Liberada com alerta", "Bloqueada"):
        print(f"  {s:22} {st[s]:4}")
    for arq, erro in ilegiveis:
        print(f"  ilegível: {arq} ({erro})")
    print(f"Planilha: {planilha}")
    print(f"Painel:   {painel}")
    print(f"Títulos para o contas a pagar: {len(titulos)} parcelas")
    return notas


if __name__ == "__main__":
    main()
