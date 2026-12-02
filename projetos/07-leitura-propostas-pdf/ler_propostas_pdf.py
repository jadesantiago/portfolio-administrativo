#!/usr/bin/env python3
"""
Leitura de propostas de fornecedores em PDF.

Cada fornecedor manda a proposta num layout diferente. O leitor não depende de layout:
1. Tira do PDF cada pedaço de texto com a posição na página (pypdf).
2. Junta os pedaços em linhas e procura os campos pelos rótulos de costume
   (número, data, validade, pagamento, entrega, frete, IPI, total).
3. Identifica o fornecedor pelo CNPJ (com dígito verificador conferido e que não seja o da própria empresa).
4. Acha a tabela de itens pelo cabeçalho (descrição, quantidade, unidade, preço, total) e lê cada linha
   pela coluna em que o texto está, mesmo quando a tabela continua na página seguinte.
5. Liga cada item a um material da solicitação: pelo código, quando o fornecedor escreve o nosso,
   ou pela descrição parecida. Converte a unidade do fornecedor para a nossa (t -> kg, barra de 6 m -> m).
6. Confere as contas (quantidade x preço = total da linha; soma = total da proposta) e aponta o que conferir.
7. Grava a planilha de propostas no formato do mapa de cotações (projeto 5) e roda o mapa.

Saídas em ./saida:
    <solicitação>_propostas.xlsx   Solicitação + Propostas (prontas para o mapa) + Origem de cada número + Conferência
    painel.html                    conferência visual: a página lida, com cada campo marcado

Uso:
    python ler_propostas_pdf.py
    python ler_propostas_pdf.py --pasta entrada --solicitacao ..\\05-mapa-cotacoes\\entrada\\SC-2026-0047.xlsx
"""
import argparse
import base64
import datetime as dt
import importlib.util
import json
import re
import sqlite3
import unicodedata
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pypdf import PdfReader
from pypdf import mult

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parents[1] / "base-de-dados" / "dados" / "metalurgica_modelo.sqlite"
LOGO = AQUI.parents[1] / "base-de-dados" / "logo_metalurgica_modelo.svg"
EMPRESA = json.loads((AQUI.parents[1] / "base-de-dados" / "dados" / "empresa.json").read_text(encoding="utf-8"))
SOLICITACAO = AQUI.parent / "05-mapa-cotacoes" / "entrada" / "SC-2026-0047.xlsx"
HOJE_PADRAO = "2026-12-02"
MESES = ["janeiro", "fevereiro", "marco", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro",
         "novembro", "dezembro"]


def carregar_mapa():
    """O módulo do mapa de cotações (projeto 5), para ler a solicitação e montar o mapa."""
    spec = importlib.util.spec_from_file_location("mapa_cotacoes", AQUI.parent / "05-mapa-cotacoes" / "mapa_cotacoes.py")
    mc = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mc)
    return mc


# --------------------------------------------------------------------------- #
# texto e números
# --------------------------------------------------------------------------- #
def dobrar(s):
    """minúsculas e sem acento, letra a letra (o texto continua com o mesmo tamanho)."""
    return "".join((unicodedata.normalize("NFKD", c)[:1] or c).lower() for c in s)


def numero(s):
    """'9.130,00' -> 9130.0 ; '2,550' -> 2.55 ; '5.100' -> 5100.0 ; texto sem número -> None"""
    if s is None:
        return None
    m = re.search(r"-?\d[\d.,]*", s)
    if not m:
        return None
    t = m.group().rstrip(".,")
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
        t = t.replace(".", "")
    return float(t)


def brl(v):
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def n_br(v, casas=2):
    s = f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s.rstrip("0").rstrip(",") if casas > 2 else s


def cnpj_valido(c):
    d = [int(x) for x in re.sub(r"\D", "", c)]
    if len(d) != 14 or len(set(d)) == 1:
        return False
    for n in (12, 13):
        pesos = list(range(n - 7, 1, -1)) + list(range(9, 1, -1))
        r = sum(a * b for a, b in zip(d[:n], pesos)) % 11
        if d[n] != (0 if r < 2 else 11 - r):
            return False
    return True


# --------------------------------------------------------------------------- #
# 1. pedaços de texto com posição
# --------------------------------------------------------------------------- #
def largura(texto, fs, fonte):
    """Largura aproximada do texto (o PDF não guarda a largura de cada pedaço de forma simples)."""
    if "courier" in fonte:
        return 0.6 * fs * len(texto)
    w = sum(0.278 if c == " " else 0.66 if c.isupper() else 0.556 if c.isdigit() else 0.3 if c in ".,:;/-()'\"" else 0.5
            for c in texto)
    return w * fs * (1.06 if "georgia" in fonte or "times" in fonte else 1.0) * (1.06 if "bold" in fonte else 1.0)


def familia(fonte):
    return "mono" if "courier" in fonte else "serif" if ("georgia" in fonte or "times" in fonte) else "sans"


def ler_pdf(caminho):
    leitor = PdfReader(caminho)
    paginas = []
    for np_, pag in enumerate(leitor.pages):
        L, A = float(pag.mediabox.width), float(pag.mediabox.height)
        pedacos = []

        def visitante(texto, cm, tm, fd, fs):
            if not texto or not texto.strip():
                return
            m = mult(tm, cm)
            escala = (m[0] ** 2 + m[1] ** 2) ** 0.5 or 1
            tam = fs * escala
            fonte = str((fd or {}).get("/BaseFont", "")).lower()
            for k, parte in enumerate(texto.split("\n")):
                if not parte.strip():
                    continue
                desloc = (len(parte) - len(parte.lstrip())) * 0.278 * tam
                limpo = parte.strip()
                pedacos.append({"p": np_, "x": round(m[4] + desloc, 1), "y": round(A - m[5] + k * tam * 1.2, 1),
                                "fs": round(tam, 1), "t": limpo, "f": familia(fonte), "b": "bold" in fonte,
                                "w": round(largura(limpo, tam, fonte), 1)})

        pag.extract_text(visitor_text=visitante)
        imagem = None
        if not pedacos:
            try:
                img = pag.images[0]
                ext = Path(img.name).suffix.lower().lstrip(".") or "png"
                imagem = f"data:image/{'jpeg' if ext in ('jpg', 'jpeg') else ext};base64," + base64.b64encode(img.data).decode()
            except (IndexError, Exception):
                imagem = None
        paginas.append({"w": L, "h": A, "pedacos": pedacos, "imagem": imagem})
    return paginas


def montar_linhas(paginas):
    """Agrupa os pedaços pela altura na página. Cada linha guarda o texto e onde começa cada pedaço."""
    linhas = []
    for pg in paginas:
        resto = sorted(range(len(pg["pedacos"])), key=lambda i: (pg["pedacos"][i]["y"], pg["pedacos"][i]["x"]))
        atual, y0 = [], None
        for i in resto:
            pc = pg["pedacos"][i]
            if atual and abs(pc["y"] - y0) > max(2.5, pc["fs"] * 0.35):
                linhas.append(atual)
                atual = []
            if not atual:
                y0 = pc["y"]
            atual.append(pc)
        if atual:
            linhas.append(atual)
    saida = []
    for ln in linhas:
        ln.sort(key=lambda p: p["x"])
        texto, spans = "", []
        for pc in ln:
            if texto:
                texto += " "
            spans.append((len(texto), len(texto) + len(pc["t"]), pc))
            texto += pc["t"]
        saida.append({"texto": texto, "dobrado": dobrar(texto), "spans": spans, "pedacos": ln, "p": ln[0]["p"], "y": ln[0]["y"]})
    return saida


def caixa(pc):
    return {"p": pc["p"], "x": pc["x"], "y": pc["y"] - pc["fs"] * 0.92, "w": pc["w"], "h": pc["fs"] * 1.22}


def caixas_do_trecho(linha, ini, fim):
    """Caixas dos pedaços de uma linha que cobrem o trecho [ini, fim) do texto, recortadas no trecho."""
    out = []
    for a, b, pc in linha["spans"]:
        if b <= ini or a >= fim:
            continue
        n = max(1, len(pc["t"]))
        x0 = pc["x"] + pc["w"] * max(0, ini - a) / n
        x1 = pc["x"] + pc["w"] * min(n, fim - a) / n
        cx = caixa(pc)
        cx["x"], cx["w"] = round(x0, 1), round(max(4, x1 - x0), 1)
        out.append(cx)
    return out


# --------------------------------------------------------------------------- #
# 2. campos do cabeçalho
# --------------------------------------------------------------------------- #
def procurar(linhas, padroes, depois=None):
    """Primeira linha em que algum padrão casa. Devolve (match, linha) ou (None, None)."""
    for ln in linhas:
        for p in padroes:
            m = re.search(p, ln["dobrado"])
            if m and (depois is None or depois(m, ln)):
                return m, ln
    return None, None


def campo(nome, linha, m, grupo, valor, status="ok", nota=""):
    ini, fim = (m.span(grupo) if grupo is not None else m.span()) if m else (0, 0)
    return {"campo": nome, "lido": linha["texto"][ini:fim].strip() if linha else "", "valor": valor, "status": status,
            "nota": nota, "caixas": caixas_do_trecho(linha, ini, fim) if linha else []}


def ler_cabecalho(linhas, cadastro, hoje):
    campos, alertas = {}, []
    # fornecedor pelo CNPJ
    proprio = re.sub(r"\D", "", EMPRESA["cnpj"])
    forn = None
    for ln in linhas:
        for m in re.finditer(r"\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2}", ln["texto"]):
            dig = re.sub(r"\D", "", m.group())
            if dig == proprio:
                continue
            ok = cnpj_valido(dig)
            achado = next((f for f in cadastro.values() if re.sub(r"\D", "", f["cnpj"] or "") == dig), None)
            if ok and achado:
                forn = achado
                campos["fornecedor"] = campo("Fornecedor (CNPJ)", ln, m, None, f"{achado['fornecedor_id']} · {achado['razao_social']}",
                                             nota=f"CNPJ {m.group()} confere com o cadastro")
            elif "fornecedor" not in campos:
                campos["fornecedor"] = campo("Fornecedor (CNPJ)", ln, m, None, m.group(), "erro",
                                             "CNPJ com dígito inválido" if not ok else "CNPJ fora do cadastro de fornecedores")
        if forn:
            break
    if not forn:
        alertas.append({"nivel": "erro", "texto": "Fornecedor não identificado: nenhum CNPJ do cadastro no PDF.",
                        "caixas": campos.get("fornecedor", {}).get("caixas", [])})

    m, ln = procurar(linhas, [r"\bn[o°]\.?\s*:?\s*([a-z]{0,4}-?\d[\w\-/]*)", r"(?:orcamento|proposta|cotacao)\s+([a-z]{2,4}-\d[\d\-/]*)"])
    campos["numero"] = campo("Número da proposta", ln, m, 1, ln["texto"][m.start(1):m.end(1)].upper() if m else None,
                             "ok" if m else "conferir", "" if m else "não encontrado")

    m, ln = procurar(linhas, [r"(?:data|emissao)\s*:?\s*(\d{2}/\d{2}/\d{4})"])
    if m:
        emissao = dt.datetime.strptime(m.group(1), "%d/%m/%Y").date()
        campos["data"] = campo("Data", ln, m, 1, emissao)
    else:
        m, ln = procurar(linhas, [r"(\d{1,2}) de (" + "|".join(MESES) + r") de (\d{4})"])
        emissao = dt.date(int(m.group(3)), MESES.index(m.group(2)) + 1, int(m.group(1))) if m else None
        campos["data"] = campo("Data", ln, m, None, emissao, "ok" if m else "conferir",
                               "data por extenso" if m else "não encontrada; usei a data de hoje")
    emissao = emissao or hoje

    m, ln = procurar(linhas, [r"valid\w*[^0-9]{0,40}?(\d{2}/\d{2}/\d{4})"])
    if m:
        validade = dt.datetime.strptime(m.group(1), "%d/%m/%Y").date()
        campos["validade"] = campo("Validade", ln, m, 1, validade)
    else:
        m, ln = procurar(linhas, [r"valid\w*[^0-9]{0,40}?(\d+)\s*dias"])
        validade = emissao + dt.timedelta(days=int(m.group(1))) if m else None
        campos["validade"] = campo("Validade", ln, m, None, validade, "ok" if m else "conferir",
                                   f"{m.group(1)} dias a partir de {emissao:%d/%m/%Y}" if m else "não encontrada")
    if validade and validade < hoje:
        campos["validade"]["status"] = "erro"
        alertas.append({"nivel": "erro", "texto": f"Proposta vencida em {validade:%d/%m/%Y}. O mapa deixa de fora.",
                        "caixas": campos["validade"]["caixas"]})

    m, ln = procurar(linhas, [r"(?:pagamento|pagto|pgto)[^0-9]*?((?:\d+\s*(?:/|,|e|-)\s*)*\d+)\s*(?:dias|ddl|dd|d)\b",
                              r"(?:pagamento|pagto|pgto)[^a-z]*(a vista|antecipado)"])
    if m and m.group(1)[0].isdigit():
        dias = [int(x) for x in re.findall(r"\d+", m.group(1))]
        cond = "/".join(map(str, dias)) + " dias"
    elif m:
        cond = "À vista"
    else:
        cond = None
    campos["pagamento"] = campo("Condição de pagamento", ln, m, None, cond, "ok" if m else "conferir",
                                "" if m else "não encontrada")

    m, ln = procurar(linhas, [r"entrega\s*:?\s*(?:em\s*)?(\d+)\s*dias(\s*uteis)?"])
    if m:
        prazo = int(m.group(1))
        nota = ""
        if m.group(2):
            prazo, nota = -(-prazo * 7 // 5), f"{m.group(1)} dias úteis = {-(-prazo * 7 // 5)} dias corridos"
        campos["entrega"] = campo("Prazo de entrega (dias)", ln, m, None, prazo, "ok", nota)
    else:
        campos["entrega"] = campo("Prazo de entrega (dias)", None, None, None, None, "conferir", "não encontrado")

    m, ln = procurar(linhas, [r"frete\b.*"])
    if m and "cif" in m.group():
        campos["frete"] = campo("Frete", ln, m, None, 0.0, "ok", "CIF: por conta do fornecedor")
    elif m and "fob" in m.group():
        v = re.search(r"r\$\s*([\d.]+,\d{2})", m.group())
        if v:
            mm = re.search(r"fob.*", ln["dobrado"])
            campos["frete"] = campo("Frete", ln, mm, None, numero(v.group(1)), "ok", "FOB: por nossa conta")
        else:
            campos["frete"] = campo("Frete", ln, m, None, None, "conferir", "FOB sem valor: pedir o valor do frete")
    else:
        campos["frete"] = campo("Frete", ln, m, None, 0.0, "conferir", "frete não informado: considerei CIF")
    if campos["frete"]["valor"] is None:
        alertas.append({"nivel": "alerta", "texto": "Frete FOB sem valor: pedir ao fornecedor.", "caixas": campos["frete"]["caixas"]})

    m, ln = procurar(linhas, [r"\bipi\b[^%0-9]*(inclus\w*|isent\w*|(\d+[.,]?\d*)\s*%)"])
    if m:
        campos["ipi"] = campo("IPI", ln, m, None, numero(m.group(2)) if m.group(2) else 0.0, "ok",
                              "incluso no preço" if "inclus" in m.group(1) else "")
    else:
        campos["ipi"] = campo("IPI", None, None, None, None, "ok", "por item, na tabela")

    m, ln = procurar(linhas, [r"total[^0-9]*?(?:r\$)?\s*:?\s*([\d.]+,\d{2})\s*$"])
    campos["total"] = campo("Total da proposta", ln, m, 1, numero(m.group(1)) if m else None,
                            "ok" if m else "conferir", "" if m else "não encontrado")
    return forn, campos, alertas


# --------------------------------------------------------------------------- #
# 3. tabela de itens
# --------------------------------------------------------------------------- #
PAPEIS = [("codigo", r"^cod"), ("item", r"^(item|it)$"), ("descricao", r"^descr"), ("quantidade", r"^(qtd|qtde|quant)"),
          ("unidade", r"^(un|und|unid)\.?$"), ("preco", r"unit"), ("ipi", r"^ipi"), ("total", r"total")]


def papel(texto):
    t = dobrar(texto).strip()
    return next((nome for nome, p in PAPEIS if re.search(p, t)), None)


def cabecalho_tabela(ln):
    cols = [(papel(pc["t"]), pc) for pc in ln["pedacos"]]
    papeis = {p for p, _ in cols if p}
    if {"descricao", "preco"} <= papeis and len(papeis) >= 4:
        return [(p, pc) for p, pc in cols if p]
    return None


def coluna_de(pc, colunas):
    a0, a1 = pc["x"], pc["x"] + pc["w"]
    melhor, sobra = None, 0
    for nome, h in colunas:
        s = min(a1, h["x"] + h["w"]) - max(a0, h["x"])
        if s > sobra:
            melhor, sobra = nome, s
    if melhor:
        return melhor
    centro = (a0 + a1) / 2
    return min(colunas, key=lambda c: abs(c[1]["x"] + c[1]["w"] / 2 - centro))[0]


def ler_tabela(linhas):
    colunas, itens = None, []
    for ln in linhas:
        cab = cabecalho_tabela(ln)
        if cab:
            colunas = cab
            continue
        if not colunas:
            continue
        if re.search(r"\btotal\b", ln["dobrado"]) or re.match(r"\s*(condic|cond\.|pagamento|frete|prazo)", ln["dobrado"]):
            break
        celulas = {}
        for pc in ln["pedacos"]:
            celulas.setdefault(coluna_de(pc, colunas), []).append(pc)
        txt = {k: " ".join(p["t"] for p in v) for k, v in celulas.items()}
        if not txt.get("descricao") or numero(txt.get("quantidade")) is None:
            continue
        preco = numero(txt.get("preco"))
        it = {"descricao": txt["descricao"], "codigo": txt.get("codigo", ""), "unidade": (txt.get("unidade") or "").strip(),
              "quantidade": numero(txt.get("quantidade")), "preco": preco,
              "total": numero(txt.get("total")), "ipi": numero(txt.get("ipi")),
              "obs": txt.get("preco", "") if preco is None else "",
              "linha": ln["texto"], "p": ln["p"],
              "caixas": {k: [caixa(p) for p in v] for k, v in celulas.items()}}
        itens.append(it)
    return itens


# --------------------------------------------------------------------------- #
# 4. ligação com a solicitação e conversão de unidade
# --------------------------------------------------------------------------- #
SINONIMOS = {"a36": "aco carbono", "sae": "aco carbono", "p/": "para", "perf": "perfurada", "cant": "cantoneira",
             "\"": " pol ", "''": " pol "}
VAZIAS = {"de", "da", "do", "para", "p", "a", "x", "e", "com", "em", "c", "#"}


def fichas(texto):
    t = dobrar(texto)
    for de, para in SINONIMOS.items():
        t = t.replace(de, f" {para} ")
    t = re.sub(r"(\d),(\d)", r"\1.\2", t)
    t = re.sub(r"(\d)([a-z])", r"\1 \2", t)
    t = re.sub(r"([a-z])(\d)", r"\1 \2", t)
    out = set()
    for f in re.split(r"[\s()\-#,;:]+", t):
        f = f.strip(".")
        if f and f not in VAZIAS:
            out.add(f)
    return out


def semelhanca(nossa, deles):
    """Quanto da nossa descrição aparece na do fornecedor (números pesam o dobro)."""
    a, b = fichas(nossa), fichas(deles)
    peso = lambda f: 2 if re.fullmatch(r"[\d./]+", f) else 1
    total = sum(peso(f) for f in a) or 1
    return sum(peso(f) for f in a & b) / total


UNIDADES = {"kg": ("kg", 1), "kgs": ("kg", 1), "t": ("kg", 1000), "ton": ("kg", 1000), "tonelada": ("kg", 1000),
            "m": ("m", 1), "mt": ("m", 1), "metro": ("m", 1), "m2": ("m²", 1), "m²": ("m²", 1),
            "un": ("un", 1), "pc": ("un", 1), "pç": ("un", 1), "peca": ("un", 1), "cj": ("un", 1)}


def converter(unidade, descricao):
    u = dobrar(unidade).strip(" .")
    if u in ("br", "barra", "vara"):
        m = re.search(r"barra\s*(?:de\s*)?(\d+(?:[.,]\d+)?)\s*m\b", dobrar(descricao))
        return ("m", numero(m.group(1)), f"barra de {m.group(1)} m") if m else (None, None, "barra sem comprimento")
    if u in UNIDADES:
        base, fator = UNIDADES[u]
        return base, fator, "" if fator == 1 else f"1 {unidade} = {fator:g} {base}"
    return None, None, f"unidade '{unidade}' desconhecida"


def ligar(itens, pedidos):
    """Para cada item da proposta, o material da solicitação (código, ou descrição parecida e unidade compatível)."""
    cod_validos = {p["codigo"]: p for p in pedidos}
    candidatos = []
    for i, it in enumerate(itens):
        base, fator, nota = converter(it["unidade"], it["descricao"])
        it["base"], it["fator"], it["nota_unidade"] = base, fator, nota
        cod = re.search(r"\b[Mm]\d{3}\b", it["codigo"] + " " + it["descricao"])
        if cod and cod.group().upper() in cod_validos:
            candidatos.append((2.0, i, cod.group().upper(), "código do cliente"))
            continue
        for p in pedidos:
            s = semelhanca(p["descricao"], it["descricao"])
            if base and base != p["unidade"]:
                s *= 0.3
            candidatos.append((s, i, p["codigo"], "descrição"))
    usados_i, usados_m = set(), set()
    for s, i, cod, como in sorted(candidatos, reverse=True):
        if i in usados_i or cod in usados_m or s < 0.35:
            continue
        itens[i]["material"], itens[i]["confianca"], itens[i]["ligado_por"] = cod, min(1.0, s), como
        usados_i.add(i)
        usados_m.add(cod)
    for it in itens:
        it.setdefault("material", None)
        it.setdefault("confianca", 0.0)
        it.setdefault("ligado_por", "")


# --------------------------------------------------------------------------- #
# 5. conferência de cada proposta
# --------------------------------------------------------------------------- #
def conferir(doc, pedidos):
    alertas = doc["alertas"]
    ped = {p["codigo"]: p for p in pedidos}
    soma_calc = soma_impressa = 0.0
    for it in doc["itens"]:
        it["status"], it["avisos"] = "ok", []
        mat = ped.get(it["material"])
        if it["preco"] is None:
            it["status"] = "não cotado"
            it["avisos"].append(f"fornecedor não cotou: \"{it['obs']}\"" if it["obs"] else "sem preço")
            continue
        calc = round(it["quantidade"] * it["preco"], 2)
        soma_calc += calc
        soma_impressa += it["total"] or 0
        if it["total"] is not None and abs(calc - it["total"]) > max(0.05, 0.0005 * calc):
            it["status"] = "conferir"
            it["avisos"].append(f"total da linha impresso {n_br(it['total'])}, mas {n_br(it['quantidade'], 3)} x "
                                f"{n_br(it['preco'])} = {n_br(calc)}. Usei o preço unitário; confirmar com o fornecedor.")
            alertas.append({"nivel": "alerta", "texto": f"{it['material'] or it['descricao']}: total da linha não confere "
                            f"({n_br(it['total'])} impresso, {n_br(calc)} calculado).", "caixas": it["caixas"].get("total", [])})
        if not mat:
            it["status"] = "erro"
            it["avisos"].append("não achei o material da solicitação: ligar à mão")
            alertas.append({"nivel": "erro", "texto": f"Item sem material correspondente: {it['descricao']}",
                            "caixas": it["caixas"].get("descricao", [])})
            continue
        if it["base"] != mat["unidade"]:
            it["status"] = "erro"
            it["avisos"].append(f"unidade {it['unidade']} não converte para {mat['unidade']} ({it['nota_unidade']})")
            alertas.append({"nivel": "erro", "texto": f"{mat['codigo']}: unidade {it['unidade']} não converte para {mat['unidade']}.",
                            "caixas": it["caixas"].get("unidade", [])})
            continue
        it["preco_nosso"] = round(it["preco"] / it["fator"], 4)
        it["qtd_nossa"] = round(it["quantidade"] * it["fator"], 3)
        if it["fator"] != 1:
            it["avisos"].append(f"{it['nota_unidade']}: {n_br(it['preco'])}/{it['unidade']} = {n_br(it['preco_nosso'])}/{mat['unidade']}")
        if abs(it["qtd_nossa"] - mat["quantidade"]) > 0.005 * mat["quantidade"]:
            it["avisos"].append(f"cotou {n_br(it['qtd_nossa'], 3)} {mat['unidade']}, pedimos {n_br(mat['quantidade'], 3)}")
            if it["status"] == "ok":
                it["status"] = "aviso"
            alertas.append({"nivel": "aviso", "texto": f"{mat['codigo']}: cotou {n_br(it['qtd_nossa'], 3)} {mat['unidade']} "
                            f"({n_br(it['quantidade'], 3)} {it['unidade']}); a solicitação pede {n_br(mat['quantidade'], 3)} {mat['unidade']}.",
                            "caixas": it["caixas"].get("quantidade", [])})
        if it["ligado_por"] == "descrição" and it["confianca"] < 0.75:
            it["status"] = "conferir"
            it["avisos"].append(f"ligado pela descrição com {it['confianca']:.0%} de semelhança: confirmar")
    tot = doc["campos"].get("total", {}).get("valor")
    doc["soma_calculada"] = round(soma_calc, 2)
    if tot is not None and doc["itens"]:
        if abs(soma_calc - tot) <= 0.05:
            doc["campos"]["total"]["nota"] = "confere com a soma de quantidade x preço"
        elif abs(soma_impressa - tot) <= 0.05:
            doc["campos"]["total"]["nota"] = "confere com a soma das linhas impressas"
        else:
            doc["campos"]["total"]["status"] = "conferir"
            doc["campos"]["total"]["nota"] = f"soma dos itens dá {n_br(soma_calc)}"
            alertas.append({"nivel": "alerta", "texto": f"Total da proposta {n_br(tot)} não bate com a soma dos itens {n_br(soma_calc)}.",
                            "caixas": doc["campos"]["total"]["caixas"]})
    ligados = {it["material"] for it in doc["itens"] if it["material"]}
    for p in pedidos:
        if p["codigo"] not in ligados or any(it["material"] == p["codigo"] and it["status"] == "não cotado" for it in doc["itens"]):
            alertas.append({"nivel": "info", "texto": f"{p['codigo']} {p['descricao']} não foi cotado.", "caixas": []})
    for c in doc["campos"].values():
        if c["status"] == "conferir" and c["nota"]:
            alertas.append({"nivel": "alerta", "texto": f"{c['campo']}: {c['nota']}.", "caixas": c["caixas"]})


def ler_documento(caminho, cadastro, pedidos, hoje):
    paginas = ler_pdf(caminho)
    doc = {"arquivo": caminho.name, "paginas": paginas, "campos": {}, "itens": [], "alertas": [], "fornecedor": None}
    if not any(pg["pedacos"] for pg in paginas):
        doc["status"] = "sem texto"
        doc["alertas"].append({"nivel": "erro", "texto": "PDF sem texto: é uma imagem escaneada. Passar OCR ou digitar a proposta "
                               "na planilha.", "caixas": []})
        return doc
    linhas = montar_linhas(paginas)
    forn, campos, alertas = ler_cabecalho(linhas, cadastro, hoje)
    doc.update(fornecedor=forn, campos=campos, alertas=alertas, itens=ler_tabela(linhas))
    if not doc["itens"]:
        alertas.append({"nivel": "erro", "texto": "Não achei a tabela de itens.", "caixas": []})
    ligar(doc["itens"], pedidos)
    conferir(doc, pedidos)
    niveis = {a["nivel"] for a in doc["alertas"]}
    doc["status"] = "não lida" if not forn else "conferir" if niveis & {"erro", "alerta"} else "pronta"
    return doc


# --------------------------------------------------------------------------- #
# 6. execução e saídas
# --------------------------------------------------------------------------- #
def linhas_propostas(docs):
    """Linhas para a aba Propostas do mapa de cotações (projeto 5)."""
    out = []
    for d in docs:
        if not d["fornecedor"]:
            continue
        c = d["campos"]
        for it in d["itens"]:
            if it.get("preco_nosso") is None or it["status"] == "erro":
                continue
            out.append({"fornecedor_id": d["fornecedor"]["fornecedor_id"], "material_codigo": it["material"],
                        "preco_unitario": round(it["preco_nosso"], 2), "ipi_pct": it["ipi"] if it["ipi"] is not None else (c["ipi"]["valor"] or 0),
                        "frete_total_proposta": c["frete"]["valor"] or 0, "prazo_entrega_dias": c["entrega"]["valor"],
                        "condicao_pagamento": c["pagamento"]["valor"], "validade_proposta": c["validade"]["valor"],
                        "_arquivo": d["arquivo"], "_lido": f"{n_br(it['quantidade'], 3)} {it['unidade']} x {n_br(it['preco'])}",
                        "_descricao": it["descricao"], "_status": it["status"], "_avisos": "; ".join(it["avisos"])})
    return out


def executar(pasta=AQUI / "entrada", solicitacao=SOLICITACAO, hoje=HOJE_PADRAO):
    hoje = dt.date.fromisoformat(hoje)
    mc = carregar_mapa()
    sol = mc.ler_propostas(solicitacao)
    pedidos = sol["itens"]
    con = sqlite3.connect(BASE)
    con.row_factory = sqlite3.Row
    cadastro = {r["fornecedor_id"]: dict(r) for r in con.execute("select * from fornecedores")}
    con.close()
    docs = [ler_documento(p, cadastro, pedidos, hoje) for p in sorted(Path(pasta).glob("*.pdf"))]
    props = linhas_propostas(docs)
    # roda o mapa de cotações com as propostas lidas
    sol_lida = {**sol, "propostas": [{k: v for k, v in p.items() if not k.startswith("_")} for p in props]}
    con = mc.abrir_base()
    mapa = mc.montar_mapa(sol_lida, con, hoje)
    con.close()
    campos_lidos = sum(1 for d in docs for c in d["campos"].values() if c["valor"] is not None)
    k = {"pdfs": len(docs), "lidos": sum(d["status"] in ("pronta", "conferir") for d in docs),
         "prontas": sum(d["status"] == "pronta" for d in docs), "sem_texto": sum(d["status"] == "sem texto" for d in docs),
         "linhas": len(props), "campos": campos_lidos + sum(1 for d in docs for it in d["itens"] for _ in ("q", "u", "p")),
         "conferir": sum(1 for d in docs for a in d["alertas"] if a["nivel"] in ("erro", "alerta", "aviso")),
         "recomendado": mapa["recomendado"]["total"] if mapa["recomendado"] else None}
    return {"hoje": hoje, "sol": sol, "docs": docs, "propostas": props, "mapa": mapa, "texto_mapa": mc.texto_recomendacao(mapa),
            "k": k, "mc": mc}


VERDE = "1F5130"


def gerar_planilha(destino, r):
    wb = Workbook()
    ws = wb.active
    ws.title = "Solicitação"
    sol = r["sol"]
    ws.append(["numero_solicitacao", sol["numero"]])
    ws.append(["data_solicitacao", sol["data"]])
    ws.append(["solicitante", sol["solicitante"]])
    ws.append([])
    ws.append(["material_codigo", "descricao", "unidade", "quantidade", "data_necessaria"])
    for it in sol["itens"]:
        ws.append([it["codigo"], it["descricao"], it["unidade"], it["quantidade"], it["necessario"]])
    colunas = ["fornecedor_id", "material_codigo", "preco_unitario", "ipi_pct", "frete_total_proposta", "prazo_entrega_dias",
               "condicao_pagamento", "validade_proposta"]
    wp = wb.create_sheet("Propostas")
    wp.append(colunas)
    for p in r["propostas"]:
        wp.append([p[c] for c in colunas])
    wo = wb.create_sheet("Origem")
    wo.append(["fornecedor_id", "material_codigo", "arquivo", "descrição no PDF", "lido no PDF", "preço lançado", "situação", "observações"])
    for p in r["propostas"]:
        wo.append([p["fornecedor_id"], p["material_codigo"], p["_arquivo"], p["_descricao"], p["_lido"], p["preco_unitario"],
                   p["_status"], p["_avisos"]])
    wc = wb.create_sheet("Conferência")
    wc.append(["arquivo", "fornecedor", "situação", "nível", "o que conferir"])
    for d in r["docs"]:
        nome = d["fornecedor"]["razao_social"] if d["fornecedor"] else "-"
        for a in d["alertas"] or [{"nivel": "ok", "texto": "nada a conferir"}]:
            wc.append([d["arquivo"], nome, d["status"], a["nivel"], a["texto"]])
    for w in wb.worksheets:
        lin_cab = 5 if w.title == "Solicitação" else 1
        for c in w[lin_cab]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=VERDE)
        for i in range(1, w.max_column + 1):
            larg = max(len(str(w.cell(j, i).value or "")) for j in range(1, w.max_row + 1))
            w.column_dimensions[get_column_letter(i)].width = max(12, min(70, larg + 2))
        for row in w.iter_rows(min_row=lin_cab + 1):
            for c in row:
                if isinstance(c.value, (dt.date, dt.datetime)):
                    c.number_format = "dd/mm/yyyy"
                c.alignment = Alignment(vertical="top", wrap_text=w.title in ("Conferência", "Origem"))
    wb.save(destino)


def gerar_painel(destino, r):
    iso = lambda d: d.isoformat() if isinstance(d, (dt.date, dt.datetime)) else d
    m = r["mapa"]
    docs = []
    for d in r["docs"]:
        docs.append({
            "arquivo": d["arquivo"], "status": d["status"],
            "fornecedor": {"id": d["fornecedor"]["fornecedor_id"], "nome": d["fornecedor"]["razao_social"],
                           "cnpj": d["fornecedor"]["cnpj"]} if d["fornecedor"] else None,
            "paginas": d["paginas"],
            "campos": [{**c, "valor": iso(c["valor"]), "id": k} for k, c in d["campos"].items()],
            "itens": [{k: v for k, v in it.items() if k not in ("linha",)} for it in d["itens"]],
            "alertas": d["alertas"], "soma": d.get("soma_calculada"),
        })
    rec = m["recomendado"]
    dados = {
        "gerado_em": f"{dt.datetime.now():%d/%m/%Y %H:%M}", "hoje": iso(r["hoje"]), "k": r["k"],
        "solicitacao": {"numero": r["sol"]["numero"], "itens": [{**i, "necessario": iso(i["necessario"])} for i in r["sol"]["itens"]]},
        "docs": docs,
        "propostas": [{**p, "validade_proposta": iso(p["validade_proposta"])} for p in r["propostas"]],
        "mapa": {"texto": r["texto_mapa"], "total": rec["total"] if rec else None, "escolha": rec["escolha"] if rec else {},
                 "fornecedores": [{"id": f["id"], "nome": f["nome"], "total": f["total"], "efetivo": f["efetivo"],
                                   "condicao": f["condicao"], "prazo": f["prazo"], "faltam": f["faltam"], "atrasa": f["atrasa"]}
                                  for f in m["fornecedores"]]},
    }
    js = json.dumps(dados, ensure_ascii=False).replace("</", "<\\/")
    logo = LOGO.read_text(encoding="utf-8").replace("<svg ", '<svg class="logo" ', 1)
    modelo = (AQUI / "painel_modelo.html").read_text(encoding="utf-8")
    destino.write_text(modelo.replace("/*__DADOS__*/null", js).replace("<!--__LOGO__-->", logo), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description="Lê propostas de fornecedores em PDF e lança no mapa de cotações.")
    ap.add_argument("--pasta", type=Path, default=AQUI / "entrada", help="pasta com os PDFs das propostas")
    ap.add_argument("--solicitacao", type=Path, default=SOLICITACAO, help="planilha da solicitação (formato do projeto 5)")
    ap.add_argument("--hoje", default=HOJE_PADRAO)
    ap.add_argument("--saida", type=Path, default=AQUI / "saida")
    args = ap.parse_args()
    r = executar(args.pasta, args.solicitacao, args.hoje)
    args.saida.mkdir(parents=True, exist_ok=True)
    planilha = args.saida / f"{r['sol']['numero']}_propostas.xlsx"
    gerar_planilha(planilha, r)
    gerar_painel(args.saida / "painel.html", r)
    for d in r["docs"]:
        nome = d["fornecedor"]["razao_social"] if d["fornecedor"] else "-"
        print(f"{d['arquivo'][:42]:42} {d['status']:10} {nome[:32]:32} {len(d['itens'])} itens")
        for c in d["campos"].values():
            v = c["valor"]
            v = f"{v:%d/%m/%Y}" if isinstance(v, dt.date) else v
            print(f"     {c['campo']:24} {str(v):40} {c['status']:8} {c['nota']}")
        for it in d["itens"]:
            print(f"     - {it['material'] or '???':5} {it['descricao'][:36]:36} {it['quantidade']:>9g} {it['unidade']:3} "
                  f"{it['preco'] if it['preco'] is not None else '-':>9} -> {it.get('preco_nosso', '-')} {it['status']} "
                  f"{'; '.join(it['avisos'])}")
        for a in d["alertas"]:
            print(f"     [{a['nivel']}] {a['texto']}")
    k = r["k"]
    print(f"\n{k['pdfs']} PDFs: {k['prontas']} prontas, {k['lidos'] - k['prontas']} para conferir, {k['sem_texto']} sem texto; "
          f"{k['linhas']} linhas lançadas")
    print("Mapa:", r["texto_mapa"])
    print(f"Planilha: {planilha}")
    print(f"Painel:   {args.saida / 'painel.html'}")


if __name__ == "__main__":
    main()
