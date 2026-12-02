#!/usr/bin/env python3
"""
Testes da leitura de propostas em PDF.

1. Peças: números no formato brasileiro, dígito do CNPJ, conversão de unidade, semelhança de descrições.
2. Cabeçalho de cada PDF: fornecedor, número, pagamento, entrega, frete e validade conferem com o que foi impresso.
3. A prova principal: as linhas lidas dos PDFs são iguais, uma a uma, às que foram digitadas à mão
   na planilha de exemplo do projeto 5, e o mapa chega à mesma recomendação.
4. O que tem de virar alerta vira: total de linha errado, quantidade diferente, item não cotado, PDF escaneado.
5. Fornecedor fora do cadastro: a proposta não entra no mapa.

Uso: python testar_leitura.py   (os PDFs de exemplo são criados por gerar_exemplo.py)
"""
import datetime as dt
import sys

import ler_propostas_pdf as L

ok = True


def checar(cond, msg):
    global ok
    print(("  OK    " if cond else "  FALHA ") + msg)
    ok &= bool(cond)


print("1. Peças")
checar(L.numero("9.130,00") == 9130 and L.numero("2,550") == 2.55 and L.numero("5.100") == 5100
       and L.numero("187,09") == 187.09 and L.numero("217") == 217 and L.numero("não fornecemos") is None,
       "números no formato brasileiro (milhar com ponto, decimal com vírgula)")
checar(L.cnpj_valido(L.EMPRESA["cnpj"]) and L.cnpj_valido("19.955.939/0001-38") and not L.cnpj_valido("19.955.939/0001-39")
       and not L.cnpj_valido("11.111.111/1111-11"), "dígito verificador do CNPJ")
checar(L.converter("T", "chapa")[:2] == ("kg", 1000) and L.converter("BR", "TUBO 6\" - BARRA 6 M")[:2] == ("m", 6)
       and L.converter("M2", "")[:2] == ("m²", 1) and L.converter("BR", "tubo")[0] is None,
       "conversão de unidade: tonelada, barra de 6 m, m²; barra sem comprimento não converte")
checar(L.semelhanca("Chapa aço carbono 4,75 mm", "CHAPA LAMINADA A QUENTE ASTM A36 4,75MM (3/16\")")
       > L.semelhanca("Chapa perfurada para peneira 3 mm", "CHAPA LAMINADA A QUENTE ASTM A36 4,75MM (3/16\")"),
       "a chapa de 4,75 mm é mais parecida com a chapa A36 4,75 que a chapa perfurada")

r = L.executar()
docs = {d["fornecedor"]["fornecedor_id"] if d["fornecedor"] else d["arquivo"]: d for d in r["docs"]}
HOJE = r["hoje"]
val = lambda fid, c: docs[fid]["campos"][c]["valor"]

print("2. Cabeçalho de cada PDF")
esperado = {
    "F001": ("4471/2026", "28/56 dias", 7, 0.0),
    "F002": ("ORC-26-1187", "30/60/90 dias", 10, 0.0),
    "F003": ("2026/0893", "28 dias", 14, 1850.0),
}
for fid, (n, cond, prazo, frete) in esperado.items():
    lido = (val(fid, "numero"), val(fid, "pagamento"), val(fid, "entrega"), val(fid, "frete"))
    checar(lido == (n, cond, prazo, frete), f"{fid}: nº {n}, {cond}, {prazo} dias, frete {frete:g}  (lido {lido})")
checar(all(val(f, "validade") == HOJE + dt.timedelta(days=10) for f in esperado),
       "validade 12/12/2026 nos três: data escrita (F001, F002) e '10 dias' contados da emissão (F003)")
checar(val("F002", "data") == HOJE and docs["F002"]["campos"]["data"]["nota"] == "data por extenso", "data por extenso ('2 de dezembro de 2026')")
checar(all(docs[f]["campos"]["fornecedor"]["caixas"] for f in esperado), "cada campo lido tem a posição marcada na página")

print("3. Igual ao lançamento à mão (projeto 5)")
mc = r["mc"]
sol_mao = mc.ler_propostas(mc.EXEMPLO)
chave = lambda p: (p["fornecedor_id"], p["material_codigo"], round(float(p["preco_unitario"]), 2), float(p["ipi_pct"] or 0),
                   float(p["frete_total_proposta"] or 0), int(p["prazo_entrega_dias"]), p["condicao_pagamento"],
                   mc.data(p["validade_proposta"]))
mao = sorted(chave(p) for p in sol_mao["propostas"])
pdf = sorted(chave(p) for p in r["propostas"])
checar(len(pdf) == len(mao) == 14, f"{len(pdf)} linhas lidas dos PDFs, {len(mao)} digitadas à mão")
dif = sorted(set(mao) ^ set(pdf))
checar(not dif, "todas as linhas são iguais (preço, IPI, frete, prazo, condição, validade)" + (f": {dif}" if dif else ""))
m_mao = mc.montar_mapa(sol_mao, mc.abrir_base(), HOJE)
m_pdf = r["mapa"]
checar(m_pdf["recomendado"]["escolha"] == m_mao["recomendado"]["escolha"]
       and abs(m_pdf["recomendado"]["total"] - m_mao["recomendado"]["total"]) < 0.01,
       f"o mapa recomenda a mesma compra: {L.brl(m_pdf['recomendado']['total'])}")

print("4. Alertas")
it = lambda fid, cod: next(i for i in docs[fid]["itens"] if i["material"] == cod)
checar(it("F003", "M006")["status"] == "conferir" and it("F003", "M006")["preco_nosso"] == 9.23,
       "F003: total da linha da cantoneira impresso errado vira alerta, e vale o preço unitário")
checar(docs["F003"]["campos"]["total"]["status"] == "ok", "F003: o total da proposta bate com quantidade x preço, o que confirma o erro na linha")
t = it("F002", "M007")
checar(t["qtd_nossa"] == 222 and t["preco_nosso"] == 190.83 and t["status"] == "aviso",
       "F002: 37 barras de 6 m = 222 m (pedimos 217), 1.144,98 por barra = 190,83 por m, com aviso")
checar(it("F002", "M002")["preco_nosso"] == 9.13, "F002: 9.130,00 por tonelada = 9,13 por kg")
checar(it("F001", "M031")["status"] == "não cotado" and not any(p["fornecedor_id"] == "F001" and p["material_codigo"] == "M031"
                                                                  for p in r["propostas"]),
       "F001: chapa perfurada 'não fornecemos' fica de fora do mapa")
scan = next(d for d in r["docs"] if d["arquivo"].startswith("scan"))
checar(scan["status"] == "sem texto" and scan["paginas"][0]["imagem"], "PDF escaneado: avisa que não tem texto e mostra a imagem")
checar(docs["F001"]["status"] == "pronta" and docs["F002"]["status"] == "pronta" and docs["F003"]["status"] == "conferir",
       "situação: F001 e F002 prontas, F003 para conferir")

print("5. Fornecedor fora do cadastro")
import sqlite3
con = sqlite3.connect(L.BASE)
con.row_factory = sqlite3.Row
cadastro = {x["fornecedor_id"]: dict(x) for x in con.execute("select * from fornecedores where fornecedor_id <> 'F001'")}
con.close()
d = L.ler_documento(L.AQUI / "entrada" / "Proposta 4471-2026 Acos Centro-Oeste.pdf", cadastro, r["sol"]["itens"], HOJE)
checar(d["status"] == "não lida" and not L.linhas_propostas([d]), "sem o fornecedor no cadastro, a proposta não entra no mapa")

print("\nTUDO OK" if ok else "\nHÁ FALHAS")
sys.exit(0 if ok else 1)
