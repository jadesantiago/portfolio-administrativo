#!/usr/bin/env python3
"""
Cria em entrada/ os PDFs das propostas da cotação SC-2026-0047 (projeto 5), cada fornecedor com o seu layout,
como chegam por e-mail:

    F001 Aços Centro-Oeste       tabela arrumada, com o código do cliente; não cota a chapa perfurada
    F002 Siderúrgica Vale do Pará  descrições do próprio fornecedor, aço em R$/tonelada e tubo em barras de 6 m
    F003 Distribuidora Metal Forte  duas páginas, frete FOB e um total de linha digitado errado
    digitalizada                 proposta escaneada: só imagem, sem texto

Os preços são os mesmos da planilha de exemplo do projeto 5: lendo os PDFs, o mapa tem de chegar
à mesma recomendação.

O PDF é impresso pelo Edge ou Chrome em modo invisível (headless), como no projeto 3.
"""
import datetime as dt
import html
import math
import sqlite3
import subprocess
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parents[1] / "base-de-dados" / "dados" / "metalurgica_modelo.sqlite"
ENTRADA = AQUI / "entrada"
HOJE = dt.date(2026, 12, 2)
NAVEGADORES = [Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
               Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
               Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")]
# mesmos fatores do projeto 5 (preço = custo médio x fator, truncado no centavo)
FATORES = {
    "F001": {"M002": 0.990, "M005": 0.990, "M006": 0.980, "M007": 1.000, "M031": None},
    "F002": {"M002": 0.995, "M005": 1.000, "M006": 1.000, "M007": 1.020, "M031": 1.010},
    "F003": {"M002": 0.975, "M005": 0.975, "M006": 0.970, "M007": 0.950, "M031": 0.990},
}
QTD = {"M002": 2550, "M005": 5100, "M006": 4300, "M007": 217, "M031": 58}
CLIENTE = ("Metalúrgica Modelo Ltda.", "15.881.399/0001-34", "Av. das Indústrias, 1200 – Distrito Industrial, Pará de Minas/MG")


def n2(v, casas=2):
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def imprimir(html_txt, destino):
    navegador = next((n for n in NAVEGADORES if n.exists()), None)
    if not navegador:
        raise SystemExit("Edge ou Chrome não encontrado.")
    with tempfile.TemporaryDirectory() as tmp:
        fonte = Path(tmp) / "doc.html"
        fonte.write_text(html_txt, encoding="utf-8")
        subprocess.run([str(navegador), "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                        f"--user-data-dir={Path(tmp) / 'perfil'}", f"--print-to-pdf={destino}", fonte.as_uri()],
                       check=True, capture_output=True, timeout=120)


def pagina(css, corpo):
    return f"""<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><style>
@page {{ size: A4; margin: 16mm 15mm; }}
body {{ margin: 0; color: #222; }}
table {{ border-collapse: collapse; width: 100%; }}
{css}</style></head><body>{corpo}</body></html>"""


def preco(custos, cod, fid):
    f = FATORES[fid][cod]
    return None if f is None else math.floor(custos[cod]["custo_medio"] * f * 100) / 100


# --------------------------------------------------------------------------- #
def f001(custos, forn):
    linhas, total = [], 0
    for i, cod in enumerate(QTD, 1):
        m, p = custos[cod], preco(custos, cod, "F001")
        if p is None:
            linhas.append(f"<tr><td>{i}</td><td>{cod}</td><td>{html.escape(m['descricao'])}</td><td>{m['unidade']}</td>"
                          f"<td class=n>{n2(QTD[cod], 0)}</td><td colspan=2 class=nc>não fornecemos este item</td></tr>")
            continue
        t = round(p * QTD[cod], 2)
        total += t
        linhas.append(f"<tr><td>{i}</td><td>{cod}</td><td>{html.escape(m['descricao'])}</td><td>{m['unidade']}</td>"
                      f"<td class=n>{n2(QTD[cod], 0)}</td><td class=n>{n2(p)}</td><td class=n>{n2(t)}</td></tr>")
    css = """body{font:10.5pt Arial,sans-serif} h1{font-size:20pt;margin:0;color:#0b3d6e}
.topo{display:flex;justify-content:space-between;border-bottom:3px solid #0b3d6e;padding-bottom:8px;margin-bottom:14px}
.topo small{display:block;color:#555;font-size:9pt}
th{background:#0b3d6e;color:#fff;font-size:9pt;text-align:left;padding:6px}
td{border-bottom:1px solid #ccd;padding:6px;font-size:9.5pt} .n{text-align:right} .nc{color:#a00;font-style:italic}
.tot td{font-weight:bold;border:0} .cond{margin-top:18px;line-height:1.7} .ass{margin-top:40px;font-size:9pt;color:#555}"""
    corpo = f"""<div class=topo><div><h1>{forn['razao_social']}</h1>
<small>CNPJ {forn['cnpj']} · Rua dos Laminados, 455 – {forn['cidade']}/{forn['uf']} · vendas@acoscentrooeste.exemplo</small></div>
<div style="text-align:right"><b>PROPOSTA COMERCIAL</b><br>Nº 4471/2026<br>Data: {HOJE:%d/%m/%Y}</div></div>
<p><b>Cliente:</b> {CLIENTE[0]} – CNPJ {CLIENTE[1]}<br><b>Ref.:</b> sua solicitação SC-2026-0047</p>
<table><tr><th>Item</th><th>Cód. cliente</th><th>Descrição</th><th>Un</th><th class=n>Qtd</th><th class=n>Preço unit. (R$)</th><th class=n>Total (R$)</th></tr>
{''.join(linhas)}<tr class=tot><td colspan=6 class=n>TOTAL DA PROPOSTA</td><td class=n>{n2(total)}</td></tr></table>
<div class=cond><b>Condições comerciais</b><br>
Pagamento: 28 e 56 dias<br>Prazo de entrega: 7 dias<br>Frete: CIF (por nossa conta)<br>
IPI: incluso nos preços<br>Proposta válida até {HOJE + dt.timedelta(days=10):%d/%m/%Y}</div>
<div class=ass>Atenciosamente,<br>Departamento Comercial</div>"""
    return pagina(css, corpo)


DESC_F002 = {"M002": "CHAPA LAMINADA A QUENTE ASTM A36 4,75MM (3/16\")",
             "M005": "PERFIL U ENRIJECIDO 100X40X17 #2,65MM",
             "M006": "CANTONEIRA ABAS IGUAIS 2\" X 3/16\"",
             "M007": "TUBO ACO CARBONO SCH40 6\" - BARRA 6 M",
             "M031": "CHAPA PERFURADA FURO 3MM P/ PENEIRA"}


def f002(custos, forn):
    linhas, total = [], 0
    for cod in QTD:
        m, p = custos[cod], preco(custos, cod, "F002")
        if m["unidade"] == "kg":
            un, q, pu = "T", QTD[cod] / 1000, p * 1000
            qtxt = n2(q, 3)
        elif cod == "M007":
            un, q, pu = "BR", math.ceil(QTD[cod] / 6), round(p * 6, 2)
            qtxt = n2(q, 0)
        else:
            un, q, pu = "M2", QTD[cod], p
            qtxt = n2(q, 0)
        t = round(q * pu, 2)
        total += t
        linhas.append(f"<tr><td>{qtxt}</td><td>{un}</td><td>{html.escape(DESC_F002[cod])}</td>"
                      f"<td class=n>{n2(pu)}</td><td class=n>{n2(t)}</td></tr>")
    css = """body{font:10pt Georgia,serif} .marca{font:bold 15pt Georgia;letter-spacing:1px}
.cab{text-align:center;border-bottom:1px solid #000;padding-bottom:6px;margin-bottom:12px;font-size:8.5pt}
th{border-top:1px solid #000;border-bottom:1px solid #000;font-size:8.5pt;padding:5px 4px;text-align:left}
td{padding:5px 4px;font-size:9pt} .n{text-align:right} p{line-height:1.55}"""
    corpo = f"""<div class=cab><div class=marca>{forn['razao_social'].upper()}</div>
Rodovia MG-431, km 12 – {forn['cidade']}/{forn['uf']} – CNPJ: {forn['cnpj']} – Tel. (37) 3231-0000</div>
<p style="text-align:right">{forn['cidade']}, {HOJE.day} de dezembro de {HOJE.year}.</p>
<p>À<br>{CLIENTE[0].upper()}<br>A/C Setor de Compras<br>CNPJ {CLIENTE[1]}</p>
<p><b>ORÇAMENTO ORC-26-1187</b></p>
<p>Prezados, atendendo à sua consulta, apresentamos nossos preços para os materiais abaixo:</p>
<table><tr><th>QUANT.</th><th>UN.</th><th>DESCRIÇÃO DO MATERIAL</th><th class=n>VALOR UNIT.</th><th class=n>VALOR TOTAL</th></tr>
{''.join(linhas)}<tr><td colspan=4 class=n><b>VALOR TOTAL DO ORÇAMENTO R$</b></td><td class=n><b>{n2(total)}</b></td></tr></table>
<p>CONDIÇÃO DE PAGAMENTO: 30/60/90 DDL<br>ENTREGA: 10 DIAS APÓS O PEDIDO<br>FRETE: CIF PARÁ DE MINAS<br>
IMPOSTOS: IPI INCLUSO<br>VALIDADE DO ORÇAMENTO: {HOJE + dt.timedelta(days=10):%d/%m/%Y}</p>
<p>Sem mais para o momento,<br>Setor de Vendas</p>"""
    return pagina(css, corpo)


def f003(custos, forn):
    linhas, total = [], 0
    for i, cod in enumerate(QTD, 1):
        m, p = custos[cod], preco(custos, cod, "F003")
        t = round(p * QTD[cod], 2)
        total += t
        impresso = 39869.00 if cod == "M006" else t      # erro de digitação na proposta: 39.689 virou 39.869
        quebra = ' class=quebra' if i == 4 else ""
        linhas.append(f"<tr{quebra}><td>{i:02d}</td><td>{html.escape(m['descricao'])}</td><td class=n>{n2(QTD[cod], 0)}</td>"
                      f"<td>{m['unidade'].upper()}</td><td class=n>{n2(p)}</td><td class=n>0,00</td><td class=n>{n2(impresso)}</td></tr>")
    css = """body{font:10pt "Courier New",monospace} h2{font-size:13pt;margin:0 0 4px}
.box{border:1px solid #444;padding:8px;margin-bottom:10px;font-size:9pt}
th{border:1px solid #444;background:#eee;font-size:8.5pt;padding:4px} td{border:1px solid #888;padding:4px;font-size:9pt}
.n{text-align:right} tr.quebra{break-before:page} .rod{margin-top:14px;border:1px solid #444;padding:8px;line-height:1.6}"""
    corpo = f"""<div class=box><h2>DISTRIBUIDORA METAL FORTE</h2>{forn['razao_social']} · CNPJ {forn['cnpj']}<br>
Av. Industrial, 3.300 · {forn['cidade']}/{forn['uf']}</div>
<div class=box>COTAÇÃO Nº 2026/0893 &nbsp;&nbsp; EMISSÃO: {HOJE:%d/%m/%Y}<br>CLIENTE: {CLIENTE[0]} · CNPJ {CLIENTE[1]}</div>
<table><thead><tr><th>IT</th><th>DESCRIÇÃO</th><th>QTDE</th><th>UN</th><th>VL. UNIT.</th><th>IPI %</th><th>VL. TOTAL</th></tr></thead>
{''.join(linhas)}</table>
<div class=rod>TOTAL DOS PRODUTOS: R$ {n2(total)}<br>FRETE FOB: R$ 1.850,00<br>COND. PAGTO: 28 DDL<br>
PRAZO DE ENTREGA: 14 DIAS CORRIDOS<br>VALIDADE: 10 DIAS</div>"""
    return pagina(css, corpo)


def digitalizada(destino):
    """Proposta escaneada: uma imagem levemente torta, sem camada de texto."""
    img = Image.new("L", (1240, 1754), 248)
    d = ImageDraw.Draw(img)
    try:
        fonte = ImageFont.truetype("arial.ttf", 30)
    except OSError:
        fonte = ImageFont.load_default()
    texto = ["FERRAGENS OESTE MINEIRO", "ORÇAMENTO 118", "", "CHAPA 4,75 ............ R$ 9,40 / KG",
             "PERFIL U 100 ........... R$ 9,90 / KG", "", "PAGTO 28 DIAS  -  ENTREGA 5 DIAS"]
    for i, t in enumerate(texto):
        d.text((140, 180 + i * 60), t, fill=40, font=fonte)
    img = img.rotate(1.2, fillcolor=248)
    with tempfile.TemporaryDirectory() as tmp:
        png = Path(tmp) / "scan.png"
        img.save(png)
        imprimir(pagina("img{width:100%}", f'<img src="{png.as_uri()}">'), destino)


def main():
    ENTRADA.mkdir(exist_ok=True)
    con = sqlite3.connect(BASE)
    con.row_factory = sqlite3.Row
    custos = {r["material_codigo"]: dict(r) for r in con.execute("select * from materiais_estoque")}
    forn = {r["fornecedor_id"]: dict(r) for r in con.execute("select * from fornecedores")}
    con.close()
    imprimir(f001(custos, forn["F001"]), ENTRADA / "Proposta 4471-2026 Acos Centro-Oeste.pdf")
    imprimir(f002(custos, forn["F002"]), ENTRADA / "ORC-26-1187.pdf")
    imprimir(f003(custos, forn["F003"]), ENTRADA / "cotacao_2026_0893_metalforte.pdf")
    digitalizada(ENTRADA / "scan_20261202_0915.pdf")
    for p in sorted(ENTRADA.glob("*.pdf")):
        print(f"{p.name:45} {p.stat().st_size / 1024:6.1f} KB")


if __name__ == "__main__":
    main()
