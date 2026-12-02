#!/usr/bin/env python3
"""
Gera a base de dados fictícia da Metalúrgica Modelo Ltda.

Empresa inventada que fabrica equipamentos e fábricas completas de ração animal.
Serve de fonte única para todos os projetos do portfólio (contas a pagar,
cobrança, extração de NF-e, relatório comercial, previsão de caixa etc.).

Uso:
    python gerar_base.py              -> grava em ./dados
    python gerar_base.py <pasta>      -> grava na pasta indicada

A semente é fixa: rodar de novo gera exatamente a mesma base.
Todos os nomes, CNPJs, CPFs e valores são inventados.
"""
import csv
import datetime as dt
import json
import random
import sqlite3
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path
from xml.sax.saxutils import escape

SEMENTE = 2026
random.seed(SEMENTE)

AQUI = Path(__file__).resolve().parent
OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else AQUI / "dados"
INICIO = dt.date(2025, 1, 2)
FIM = dt.date(2026, 11, 30)          # data de corte da base
HOJE = dt.date(2026, 12, 2)          # "hoje" para status de vencimentos
UM = dt.timedelta(days=1)
TABELAS = {}                          # nome -> lista de dicts
DESCRICOES = {}                       # nome -> descrição para o README
ARMADILHAS = []                       # gabarito dos problemas propositais


# --------------------------------------------------------------------------- #
# utilitários
# --------------------------------------------------------------------------- #
def dias(n):
    return dt.timedelta(days=n)


def util(x, para_tras=False):
    while x.weekday() >= 5:
        x += -UM if para_tras else UM
    return x


def entre(a, b):
    x = util(a + dias(random.randint(0, max(0, (b - a).days))))
    return util(b, True) if x > b else x


def r2(x):
    return round(x + 1e-9, 2)


def sem_acento(s):
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()


def prox_mes(m):
    return (m.replace(day=28) + dias(4)).replace(day=1)


def fim_do_mes(m):
    return prox_mes(m) - UM


def meses(inicio=dt.date(2025, 1, 1)):
    m = inicio
    while m <= FIM:
        yield m
        m = prox_mes(m)


def dia_do_mes(m, d):
    return util(m.replace(day=min(d, fim_do_mes(m).day)))


def quinto_dia_util(m):
    x, c = m.replace(day=1), 0
    while True:
        if x.weekday() < 5:
            c += 1
            if c == 5:
                return x
        x += UM


def add_meses(d, n):
    m = d.month - 1 + n
    y = d.year + m // 12
    m = m % 12 + 1
    return dt.date(y, m, min(d.day, fim_do_mes(dt.date(y, m, 1)).day))


def _dv(nums, pesos):
    r = sum(n * p for n, p in zip(nums, pesos)) % 11
    return 0 if r < 2 else 11 - r


_docs = set()


def gerar_cnpj():
    while True:
        b = [random.randint(0, 9) for _ in range(8)] + [0, 0, 0, 1]
        p1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
        b.append(_dv(b, p1))
        b.append(_dv(b, [6] + p1))
        s = "".join(map(str, b))
        f = f"{s[:2]}.{s[2:5]}.{s[5:8]}/{s[8:12]}-{s[12:]}"
        if f not in _docs:
            _docs.add(f)
            return f


def gerar_cpf():
    while True:
        b = [random.randint(0, 9) for _ in range(9)]
        b.append(_dv(b, range(10, 1, -1)))
        b.append(_dv(b, range(11, 1, -1)))
        s = "".join(map(str, b))
        f = f"{s[:3]}.{s[3:6]}.{s[6:9]}-{s[9:]}"
        if f not in _docs:
            _docs.add(f)
            return f


def so_digitos(s):
    return "".join(c for c in s if c.isdigit())


PRIMEIROS = ["Ana", "Bruno", "Carla", "Daniel", "Eduarda", "Fábio", "Gabriela", "Henrique",
             "Isabela", "João", "Larissa", "Marcos", "Natália", "Otávio", "Patrícia", "Rafael",
             "Sabrina", "Thiago", "Vanessa", "Wesley", "Aline", "Rodrigo", "Camila", "Lucas",
             "Fernanda", "Gustavo", "Juliana", "Leandro", "Mariana", "Paulo", "Renata", "Sérgio",
             "Tatiane", "Vinícius", "Débora", "Diego", "Priscila", "Wagner", "Cristiano", "Luciana",
             "Márcio", "Simone", "Alexandre", "Kátia", "Roberto", "Viviane"]
SOBRENOMES = ["Almeida", "Barbosa", "Cardoso", "Costa", "Dias", "Duarte", "Ferreira", "Fonseca",
              "Gomes", "Lacerda", "Lima", "Machado", "Martins", "Melo", "Moreira", "Nogueira",
              "Oliveira", "Pinto", "Queiroz", "Rezende", "Ribeiro", "Rocha", "Santos", "Silva",
              "Souza", "Teixeira", "Vieira", "Xavier", "Campos", "Andrade", "Freitas", "Guimarães"]
_nomes = set()


def nome_pessoa():
    while True:
        a, b = random.sample(SOBRENOMES, 2)
        n = f"{random.choice(PRIMEIROS)} {a} {b}"
        if n not in _nomes:
            _nomes.add(n)
            return n


def email_de(nome, dominio="example.com"):
    p = sem_acento(nome).lower().split()
    return f"{p[0]}.{p[-1]}@{dominio}"


def tabela(nome, linhas, descricao):
    TABELAS[nome] = linhas
    DESCRICOES[nome] = descricao


# --------------------------------------------------------------------------- #
# empresa
# --------------------------------------------------------------------------- #
EMPRESA = {
    "razao_social": "Metalúrgica Modelo Ltda.",
    "nome_fantasia": "Metalúrgica Modelo",
    "cnpj": gerar_cnpj(),
    "inscricao_estadual": "001.234567.00-89",
    "cnae_principal": "2833-0/00 – Fabricação de máquinas e equipamentos para a agricultura e pecuária",
    "regime_tributario": "Lucro Presumido",
    "endereco": "Av. das Indústrias, 1200 – Distrito Industrial",
    "cidade": "Pará de Minas",
    "uf": "MG",
    "fundacao": "2001-03-12",
    "ramo": "Projeto, fabricação e montagem de equipamentos e fábricas de ração animal, sal mineral e proteinados",
    "mercados": "Brasil (MG, GO, MT, MS, SP, PR, BA, ES), Paraguai e Bolívia",
    "banco": "Banco Fictício S.A. – agência 0001 – conta corrente 12345-6",
    "saldo_bancario_inicial": 850000.00,
    "data_saldo_inicial": "2024-12-31",
    "periodo_da_base": f"{INICIO.isoformat()} a {FIM.isoformat()}",
    "observacao": "Empresa, pessoas e números inventados para fins de portfólio.",
}

# --------------------------------------------------------------------------- #
# funcionários e vendedores
# --------------------------------------------------------------------------- #
QUADRO = [  # setor, cargo, qtd, salário mín, salário máx, NRs exigidas
    ("Diretoria", "Diretor geral", 1, 22000, 22000, ""),
    ("Diretoria", "Diretor industrial", 1, 18000, 18000, "NR-12"),
    ("Engenharia", "Engenheiro mecânico", 2, 8500, 11000, "NR-12"),
    ("Engenharia", "Engenheiro eletricista", 1, 9000, 9000, "NR-10"),
    ("Engenharia", "Projetista", 2, 4800, 6200, ""),
    ("PCP", "Analista de PCP", 1, 4200, 4200, ""),
    ("PCP", "Programador de produção", 1, 3600, 3600, ""),
    ("Caldeiraria e solda", "Soldador", 6, 3100, 3900, "NR-12"),
    ("Caldeiraria e solda", "Caldeireiro", 4, 3300, 4200, "NR-12"),
    ("Caldeiraria e solda", "Ajudante de produção", 4, 1900, 2200, "NR-12"),
    ("Usinagem", "Torneiro mecânico", 2, 3500, 4300, "NR-12"),
    ("Usinagem", "Operador de CNC", 2, 3800, 4600, "NR-12"),
    ("Pintura", "Pintor industrial", 2, 2800, 3200, "NR-12"),
    ("Montagem interna", "Montador mecânico", 4, 3000, 3800, "NR-12"),
    ("Montagem externa", "Montador externo", 4, 3400, 4200, "NR-12;NR-35"),
    ("Montagem externa", "Eletricista de montagem", 2, 3800, 4500, "NR-10;NR-35"),
    ("Assistência técnica", "Técnico de assistência", 2, 4000, 4800, "NR-10;NR-12;NR-35"),
    ("Compras e almoxarifado", "Comprador", 1, 4200, 4200, ""),
    ("Compras e almoxarifado", "Almoxarife", 2, 2500, 2800, ""),
    ("Comercial", "Vendedor técnico", 4, 4500, 5500, ""),
    ("Comercial", "Assistente comercial", 1, 2900, 2900, ""),
    ("Administrativo e financeiro", "Analista financeiro", 1, 4800, 4800, ""),
    ("Administrativo e financeiro", "Assistente administrativo", 1, 2700, 2700, ""),
    ("Administrativo e financeiro", "Auxiliar de faturamento", 1, 2400, 2400, ""),
    ("Administrativo e financeiro", "Analista de departamento pessoal", 1, 4000, 4000, ""),
]

funcionarios = []


def novo_funcionario(setor, cargo, smin, smax, nrs, ativo=True):
    nome = nome_pessoa()
    if ativo:
        adm = entre(dt.date(2006, 1, 1), dt.date(2026, 10, 15))
        desl = None
    else:
        desl = entre(dt.date(2025, 2, 1), dt.date(2026, 10, 30))
        adm = entre(dt.date(2012, 1, 1), desl - dias(200))
    sal = r2(round(random.uniform(smin, smax) / 50) * 50)
    if desl:
        ult_aso, venc_aso = desl, None
    else:
        ult_aso = max(adm, FIM - dias(random.randint(0, 430)))
        venc_aso = ult_aso + dias(365)

    def nr(sigla):
        if sigla not in nrs:
            return None, None
        t = max(adm, FIM - dias(random.randint(0, 820)))
        return t, add_meses(t, 24)

    nr10, nr12, nr35 = nr("NR-10"), nr("NR-12"), nr("NR-35")
    f = {
        "matricula": f"{len(funcionarios) + 1:04d}",
        "nome": nome,
        "cpf": gerar_cpf(),
        "email": email_de(nome),
        "setor": setor,
        "cargo": cargo,
        "data_admissao": adm,
        "data_desligamento": desl,
        "situacao": "Ativo" if ativo else "Desligado",
        "salario_base": sal,
        "nrs_exigidas": nrs,
        "ultimo_aso": ult_aso,
        "vencimento_aso": venc_aso,
        "nr10_treinamento": nr10[0], "nr10_validade": nr10[1],
        "nr12_treinamento": nr12[0], "nr12_validade": nr12[1],
        "nr35_treinamento": nr35[0], "nr35_validade": nr35[1],
    }
    funcionarios.append(f)
    return f


for setor, cargo, qtd, smin, smax, nrs in QUADRO:
    for _ in range(qtd):
        novo_funcionario(setor, cargo, smin, smax, nrs)
for _ in range(7):
    setor, cargo, _, smin, smax, nrs = random.choice(QUADRO[7:17])
    novo_funcionario(setor, cargo, smin, smax, nrs, ativo=False)
# o diretor geral está na empresa desde a fundação
funcionarios[0]["data_admissao"] = dt.date(2001, 3, 12)
funcionarios[0]["ultimo_aso"] = max(funcionarios[0]["ultimo_aso"], dt.date(2001, 3, 12))

REGIOES = [
    ("V01", "MG – Centro-Oeste, Norte e Leste", 2.5),
    ("V02", "Triângulo Mineiro, GO, MT e MS", 2.5),
    ("V03", "SP, PR, BA e ES", 2.5),
    ("V04", "Exportação (Paraguai e Bolívia) e grandes contas", 2.0),
]
vend_func = [f for f in funcionarios if f["cargo"] == "Vendedor técnico"]
vendedores = [{"vendedor_id": vid, "matricula": f["matricula"], "nome": f["nome"],
               "regiao": reg, "comissao_pct": pct}
              for (vid, reg, pct), f in zip(REGIOES, vend_func)]
comprador = next(f for f in funcionarios if f["cargo"] == "Comprador")

# --------------------------------------------------------------------------- #
# clientes
# --------------------------------------------------------------------------- #
CIDADES = [  # cidade, uf, vendedor, peso
    ("Pará de Minas", "MG", "V01", 5), ("Divinópolis", "MG", "V01", 4), ("Pitangui", "MG", "V01", 3),
    ("Itaúna", "MG", "V01", 3), ("Bom Despacho", "MG", "V01", 3), ("Formiga", "MG", "V01", 2),
    ("Lavras", "MG", "V01", 2), ("Patos de Minas", "MG", "V01", 3), ("Unaí", "MG", "V01", 3),
    ("Paracatu", "MG", "V01", 2), ("Montes Claros", "MG", "V01", 2), ("Governador Valadares", "MG", "V01", 2),
    ("Araxá", "MG", "V02", 2), ("Uberlândia", "MG", "V02", 3), ("Uberaba", "MG", "V02", 3),
    ("Ituiutaba", "MG", "V02", 2), ("Rio Verde", "GO", "V02", 3), ("Jataí", "GO", "V02", 2),
    ("Goiânia", "GO", "V02", 2), ("Sorriso", "MT", "V02", 2), ("Rondonópolis", "MT", "V02", 2),
    ("Lucas do Rio Verde", "MT", "V02", 2), ("Dourados", "MS", "V02", 2), ("Campo Grande", "MS", "V02", 1),
    ("Ribeirão Preto", "SP", "V03", 2), ("Presidente Prudente", "SP", "V03", 1), ("Cascavel", "PR", "V03", 2),
    ("Toledo", "PR", "V03", 2), ("Luís Eduardo Magalhães", "BA", "V03", 2), ("Barreiras", "BA", "V03", 1),
    ("Linhares", "ES", "V03", 1),
]
EXTERIOR = [("Ciudad del Este", "Paraguai"), ("Santa Rita", "Paraguai"), ("Santa Cruz de la Sierra", "Bolívia")]
LUGARES = ["Boa Vista", "Santa Helena", "Três Irmãos", "Vale Verde", "Serra Azul", "Bom Jardim",
           "São José", "Santa Luzia", "Recanto", "Cachoeira", "Alvorada", "Esperança", "Ouro Verde",
           "Primavera", "Sol Nascente", "Bela Vista", "Água Limpa", "Capim Branco", "Rio Claro",
           "Pedra Branca", "Monte Alegre", "Campo Belo", "Palmital", "Lagoa Seca", "Santa Fé",
           "Estrela do Sul", "Barreiro", "Paraíso", "Jatobá", "Ipê Amarelo", "Aroeira", "Buriti",
           "Nova Aurora", "Horizonte", "Mata Verde", "Pontal", "Vereda", "Chapadão", "Gameleira", "Sucupira"]
SEGMENTOS = {
    "Avicultura": ["Granja {}", "Avícola {}"],
    "Suinocultura": ["Suinocultura {}", "Granja de Suínos {}"],
    "Bovinocultura de corte (confinamento)": ["Confinamento {}", "Agropecuária {}"],
    "Bovinocultura de leite": ["Fazenda {}", "Laticínios {}"],
    "Fábrica de ração comercial": ["Rações {}", "Nutrição Animal {}"],
    "Cooperativa agropecuária": ["Cooperativa dos Produtores {}"],
    "Revenda agropecuária": ["Agro {}", "Casa do Produtor {}"],
}
PESO_SEG = [3, 2, 3, 2, 2, 1, 1]
_razoes = set()


def razao_unica(fmt):
    while True:
        r = fmt.format(random.choice(LUGARES))
        if r not in _razoes:
            _razoes.add(r)
            return r


clientes, perfil_pagador = [], {}
for i in range(84):
    cid = f"C{i + 1:04d}"
    seg = random.choices(list(SEGMENTOS), PESO_SEG)[0]
    base = razao_unica(random.choice(SEGMENTOS[seg]))
    exterior = i >= 78
    if exterior:
        cidade, pais = random.choice(EXTERIOR)
        uf, vend = "EX", "V04"
        pre = "Agroganadera" if random.random() < .5 else "Avícola"
        razao = f"{pre} {base.split(' ', 1)[1]} {'S.A.' if pais == 'Paraguai' else 'S.R.L.'}"
        tipo_doc = "RUC" if pais == "Paraguai" else "NIT"
        doc = (f"{random.randint(80000000, 80099999)}-{random.randint(0, 9)}" if pais == "Paraguai"
               else str(random.randint(1000000000, 9999999999)))
        porte = random.choice(["Médio", "Grande"])
    else:
        cidade, uf, vend, _ = random.choices(CIDADES, [c[3] for c in CIDADES])[0]
        pais = "Brasil"
        if random.random() < .18 and seg in ("Bovinocultura de corte (confinamento)", "Bovinocultura de leite",
                                               "Avicultura", "Suinocultura"):
            produtor = nome_pessoa()
            razao = f"{base} – {produtor}"
            tipo_doc, doc, porte = "CPF (produtor rural)", gerar_cpf(), "Pequeno"
        else:
            razao = base + (" Ltda." if seg != "Cooperativa agropecuária" else "")
            if seg == "Cooperativa agropecuária":
                cidade_coop = cidade
                razao = f"Cooperativa Agropecuária de {cidade_coop}"
                if razao in _razoes:
                    razao = base
                _razoes.add(razao)
            tipo_doc, doc = "CNPJ", gerar_cnpj()
            porte = random.choices(["Pequeno", "Médio", "Grande"], [3, 4, 2])[0]
    if i < 6:  # alguns clientes de grande porte entram no período e geram pedidos grandes
        porte = "Grande"
    if vend == "V01" and porte == "Grande" and random.random() < .4:
        vend = "V04"  # grandes contas
    limite = {"Pequeno": random.randrange(30000, 90000, 5000),
              "Médio": random.randrange(100000, 320000, 10000),
              "Grande": random.randrange(400000, 1600000, 50000)}[porte]
    cadastro = (entre(dt.date(2009, 1, 1), dt.date(2024, 11, 30)) if random.random() < .78
                else entre(dt.date(2025, 1, 2), dt.date(2026, 9, 30)))
    slug = sem_acento(base.split(" ", 1)[1]).lower().replace(" ", "")
    clientes.append({
        "cliente_id": cid, "razao_social": razao, "tipo_documento": tipo_doc, "documento": doc,
        "segmento": seg, "porte": porte, "cidade": cidade, "uf": uf, "pais": pais,
        "vendedor_id": vend, "limite_credito": float(limite), "data_cadastro": cadastro,
        "email_financeiro": f"financeiro.{slug}@example.com",
    })
    perfil_pagador[cid] = "Bom" if exterior else random.choices(["Bom", "Médio", "Ruim"], [60, 28, 12])[0]

# cadastro com formatação inconsistente (para projetos de limpeza de dados)
pj = [c for c in clientes if c["tipo_documento"] == "CNPJ"]
for c in random.sample(pj, 6):
    if random.random() < .5:
        c["documento"] = so_digitos(c["documento"])
        ARMADILHAS.append(f"clientes: {c['cliente_id']} com CNPJ sem máscara ({c['documento']}).")
    else:
        c["razao_social"] = c["razao_social"].upper()
        ARMADILHAS.append(f"clientes: {c['cliente_id']} com razão social toda em maiúsculas.")
dup_cli = dict(random.choice([c for c in pj if c["porte"] != "Pequeno"]))
orig_id = dup_cli["cliente_id"]
dup_cli["cliente_id"] = f"C{len(clientes) + 1:04d}"
dup_cli["razao_social"] = dup_cli["razao_social"].replace(" Ltda.", " LTDA")
dup_cli["data_cadastro"] = dt.date(2026, 4, 14)
clientes.append(dup_cli)
perfil_pagador[dup_cli["cliente_id"]] = perfil_pagador[orig_id]
ARMADILHAS.append(f"clientes: {dup_cli['cliente_id']} é cadastro duplicado de {orig_id} (mesmo CNPJ, nome escrito diferente).")
cli_by_id = {c["cliente_id"]: c for c in clientes}

# --------------------------------------------------------------------------- #
# produtos, materiais, fornecedores, estrutura de produto
# --------------------------------------------------------------------------- #
PRODUTOS = [  # código, descrição, tipo, preço, peso kg, motor cv, prazo fabricação
    ("FAB-001", "Mini fábrica de ração 1 t/h", "Fábrica completa", 185000, 3200, 0, 90),
    ("FAB-002", "Fábrica de ração vertical 5 t/h", "Fábrica completa", 620000, 14500, 0, 120),
    ("FAB-003", "Fábrica de ração horizontal 10 t/h", "Fábrica completa", 980000, 23000, 0, 130),
    ("FAB-004", "Fábrica de alta performance 30 t/h", "Fábrica completa", 2450000, 52000, 0, 150),
    ("FAB-005", "Fábrica de sal mineral 3 t/h", "Fábrica completa", 540000, 12000, 0, 120),
    ("EQP-001", "Misturador horizontal de ração 1.000 kg", "Equipamento", 68000, 1450, 15, 40),
    ("EQP-002", "Misturador de pás 2.000 kg", "Equipamento", 145000, 2900, 30, 55),
    ("EQP-003", "Moinho de martelos 15 cv", "Equipamento", 32000, 620, 15, 30),
    ("EQP-004", "Moinho de alta performance MNT 125", "Equipamento", 98000, 1900, 30, 50),
    ("EQP-005", "Elevador de canecas 12 m", "Equipamento", 42000, 1100, 5, 35),
    ("EQP-006", "Rosca transportadora tubular 6 m", "Equipamento", 9800, 260, 2, 20),
    ("EQP-007", "Rosca transportadora calha 4 m", "Equipamento", 8600, 230, 2, 20),
    ("EQP-008", "Transportador Redler 10 m", "Equipamento", 56000, 1500, 5, 40),
    ("EQP-009", "Ensacadeira com balança", "Equipamento", 38000, 480, 2, 30),
    ("EQP-010", "Peneira rotativa de limpeza", "Equipamento", 47000, 850, 2, 35),
    ("EQP-011", "Silo redondo dosador 20 m³", "Equipamento", 39000, 2100, 0, 30),
    ("EQP-012", "Válvula direcional de fluxo 4 vias", "Equipamento", 6800, 140, 0, 15),
    ("EQP-013", "Cone vibratório", "Equipamento", 7400, 160, 2, 15),
    ("EQP-014", "Caçamba transportadora de pesagem", "Equipamento", 29000, 700, 3, 30),
    ("EQP-015", "Alimentador rotativo", "Equipamento", 11500, 180, 2, 20),
    ("EQP-016", "Transportador vertical Skip", "Equipamento", 64000, 1800, 5, 45),
    ("PEC-001", "Jogo de martelos para moinho (24 un)", "Peça de reposição", 1200, 26, 0, 3),
    ("PEC-002", "Peneira para moinho 3 mm", "Peça de reposição", 380, 6, 0, 3),
    ("PEC-003", "Correia para elevador 6\" (metro)", "Peça de reposição", 290, 3, 0, 3),
    ("PEC-004", "Canecas plásticas 6\" (conjunto com 10)", "Peça de reposição", 450, 4, 0, 3),
    ("PEC-005", "Rolamento autocompensador 22210", "Peça de reposição", 520, 3, 0, 2),
    ("PEC-006", "Motor elétrico 15 cv", "Peça de reposição", 6900, 95, 0, 5),
    ("PEC-007", "Motor elétrico 5 cv", "Peça de reposição", 2900, 38, 0, 5),
    ("PEC-008", "Motorredutor 3 cv", "Peça de reposição", 4800, 45, 0, 7),
    ("PEC-009", "Helicoide para rosca 6 m", "Peça de reposição", 1900, 48, 0, 7),
    ("PEC-010", "Jogo de pás para misturador", "Peça de reposição", 3200, 60, 0, 10),
    ("PEC-011", "Célula de carga 1.000 kg", "Peça de reposição", 1650, 2, 0, 3),
    ("PEC-012", "Painel elétrico de comando", "Peça de reposição", 12500, 70, 0, 15),
]
NCM_PECA = {"PEC-005": "8482.30.00", "PEC-006": "8501.52.10", "PEC-007": "8501.52.10",
            "PEC-008": "8501.52.10", "PEC-011": "8423.90.29", "PEC-012": "8537.10.90"}

MATERIAIS = [  # código, descrição, unidade, categoria, custo médio
    ("M001", "Chapa aço carbono 3 mm", "kg", "Aço", 7.90),
    ("M002", "Chapa aço carbono 4,75 mm", "kg", "Aço", 8.10),
    ("M003", "Chapa aço carbono 6,3 mm", "kg", "Aço", 8.30),
    ("M004", "Chapa aço inox 304 2 mm", "kg", "Aço", 32.00),
    ("M005", "Perfil U enrijecido 100 mm", "kg", "Aço", 8.60),
    ("M006", "Cantoneira 2\" x 3/16\"", "kg", "Aço", 8.40),
    ("M007", "Tubo aço carbono 6\"", "m", "Aço", 165.00),
    ("M008", "Barra redonda SAE 1045 2\"", "kg", "Aço", 11.20),
    ("M009", "Motor elétrico trifásico 2 cv", "un", "Motores", 1450.00),
    ("M010", "Motor elétrico trifásico 5 cv", "un", "Motores", 2350.00),
    ("M011", "Motor elétrico trifásico 15 cv", "un", "Motores", 5600.00),
    ("M012", "Motor elétrico trifásico 30 cv", "un", "Motores", 9800.00),
    ("M013", "Motorredutor 3 cv", "un", "Motores", 4300.00),
    ("M014", "Rolamento autocompensador 22210", "un", "Transmissão", 380.00),
    ("M015", "Mancal com rolamento UCP 210", "un", "Transmissão", 145.00),
    ("M016", "Correia para elevador 6\" lona", "m", "Transmissão", 185.00),
    ("M017", "Caneca plástica 6\"", "un", "Transmissão", 18.00),
    ("M018", "Correia em V B-62", "un", "Transmissão", 46.00),
    ("M019", "Tinta esmalte sintético verde", "L", "Tintas", 38.00),
    ("M020", "Primer anticorrosivo", "L", "Tintas", 29.00),
    ("M021", "Thinner", "L", "Tintas", 16.00),
    ("M022", "Parafuso sextavado zincado (sortido)", "kg", "Fixação", 24.00),
    ("M023", "Arame de solda MIG ER70S-6 1,0 mm", "kg", "Consumíveis", 14.50),
    ("M024", "Gás de solda (mistura argônio/CO2)", "m³", "Consumíveis", 32.00),
    ("M025", "Disco de corte 7\"", "un", "Consumíveis", 6.90),
    ("M026", "Célula de carga 1.000 kg", "un", "Elétrica", 980.00),
    ("M027", "Inversor de frequência 15 cv", "un", "Elétrica", 4200.00),
    ("M028", "CLP compacto", "un", "Elétrica", 3900.00),
    ("M029", "Cabo PP 4 x 4 mm²", "m", "Elétrica", 18.50),
    ("M030", "Contator 25 A", "un", "Elétrica", 165.00),
    ("M031", "Chapa perfurada para peneira 3 mm", "m²", "Aço", 210.00),
    ("M032", "Martelo temperado para moinho", "un", "Transmissão", 38.00),
]
MAT = {m[0]: m for m in MATERIAIS}

FORNECEDORES_MAT = [  # razão, cidade, uf, categoria, prazo entrega, condição
    ("Aços Centro-Oeste Ltda.", "Divinópolis", "MG", "Aço", 7, "28/56 dias"),
    ("Siderúrgica Vale do Pará Ltda.", "Pará de Minas", "MG", "Aço", 10, "30/60/90 dias"),
    ("Distribuidora Metal Forte Ltda.", "Guarulhos", "SP", "Aço", 14, "28 dias"),
    ("Motores Ômega Comércio Ltda.", "Joinville", "SC", "Motores", 15, "28/56 dias"),
    ("Eletromotores Minas Ltda.", "Contagem", "MG", "Motores", 8, "28 dias"),
    ("Rolamentos Central Ltda.", "Belo Horizonte", "MG", "Transmissão", 5, "28 dias"),
    ("Transmissão & Cia Ltda.", "Campinas", "SP", "Transmissão", 12, "28/56 dias"),
    ("Tintas Real Industrial Ltda.", "Betim", "MG", "Tintas", 6, "28 dias"),
    ("Colorpaint Distribuidora Ltda.", "Itaúna", "MG", "Tintas", 4, "À vista"),
    ("Parafusos Itaúna Ltda.", "Itaúna", "MG", "Fixação", 4, "28 dias"),
    ("Solda Fácil Comércio Ltda.", "Divinópolis", "MG", "Consumíveis", 5, "28 dias"),
    ("Gases Industriais do Oeste Ltda.", "Divinópolis", "MG", "Consumíveis", 3, "28 dias"),
    ("Elétrica Contato Distribuidora Ltda.", "Belo Horizonte", "MG", "Elétrica", 6, "28/56 dias"),
    ("Automação Prisma Ltda.", "São Paulo", "SP", "Elétrica", 15, "30/60/90 dias"),
]
FORNECEDORES_SERV = [  # razão, cidade, uf, categoria
    ("Companhia Energética Regional S.A. (fictícia)", "Belo Horizonte", "MG", "Energia elétrica"),
    ("Companhia de Saneamento Regional (fictícia)", "Pará de Minas", "MG", "Água e esgoto"),
    ("Link Fibra Telecom Ltda.", "Pará de Minas", "MG", "Telefonia e internet"),
    ("Contabilidade Exata Ltda.", "Pará de Minas", "MG", "Contabilidade"),
    ("Seguradora Horizonte S.A.", "São Paulo", "SP", "Seguros"),
    ("Manutenção Industrial MG Ltda.", "Divinópolis", "MG", "Manutenção de máquinas"),
    ("Posto Rodovia Oeste Ltda.", "Pará de Minas", "MG", "Combustível"),
    ("Transportadora Rota Mineira Ltda.", "Contagem", "MG", "Fretes sobre vendas"),
    ("Ambiental Recicla Ltda.", "Betim", "MG", "Destinação de resíduos"),
    ("Clínica Ocupacional Saúde Total Ltda.", "Pará de Minas", "MG", "Saúde ocupacional"),
    ("Hotelaria e Refeições Estrada Ltda.", "Rio Verde", "GO", "Viagens de montagem"),
    ("Banco Fictício S.A. – capital de giro", "São Paulo", "SP", "Empréstimos e financiamentos"),
    ("Sócios – distribuição de lucros", "Pará de Minas", "MG", "Distribuição de lucros"),
]
ORGAOS = [
    ("Funcionários – folha de pagamento", "Salários e encargos"),
    ("Receita Federal do Brasil (DARF/DCTFWeb)", "Tributos federais"),
    ("Secretaria de Estado de Fazenda de MG (DAE)", "Tributos estaduais"),
    ("FGTS Digital – Caixa", "FGTS"),
]

fornecedores = []
for razao, cidade, uf, cat, prazo, cond in FORNECEDORES_MAT:
    fornecedores.append({"fornecedor_id": f"F{len(fornecedores) + 1:03d}", "razao_social": razao,
                         "cnpj": gerar_cnpj(), "cidade": cidade, "uf": uf, "categoria": cat,
                         "tipo": "Materiais", "prazo_entrega_dias": prazo, "condicao_pagamento": cond})
for razao, cidade, uf, cat in FORNECEDORES_SERV:
    fornecedores.append({"fornecedor_id": f"F{len(fornecedores) + 1:03d}", "razao_social": razao,
                         "cnpj": gerar_cnpj(), "cidade": cidade, "uf": uf, "categoria": cat,
                         "tipo": "Serviços", "prazo_entrega_dias": None, "condicao_pagamento": "Boleto mensal"})
for razao, cat in ORGAOS:
    fornecedores.append({"fornecedor_id": f"F{len(fornecedores) + 1:03d}", "razao_social": razao,
                         "cnpj": None, "cidade": None, "uf": None, "categoria": cat,
                         "tipo": "Folha e tributos", "prazo_entrega_dias": None, "condicao_pagamento": "Guia"})
forn_by_id = {f["fornecedor_id"]: f for f in fornecedores}
forn_cat = defaultdict(list)
for f in fornecedores:
    if f["tipo"] == "Materiais":
        forn_cat[f["categoria"]].append(f)
FS = {f["categoria"]: f for f in fornecedores if f["tipo"] != "Materiais"}

# estrutura de produto (lista de materiais)
MOTOR_CV = {2: "M009", 5: "M010", 15: "M011", 30: "M012", 3: "M013"}
COMPOSICAO_FABRICA = {
    "FAB-001": [("EQP-003", 1), ("EQP-001", 1), ("EQP-006", 2), ("EQP-009", 1), ("EQP-012", 1)],
    "FAB-002": [("EQP-003", 1), ("EQP-001", 2), ("EQP-005", 2), ("EQP-011", 4), ("EQP-006", 3),
                ("EQP-009", 1), ("EQP-012", 2), ("EQP-014", 1)],
    "FAB-003": [("EQP-004", 1), ("EQP-002", 1), ("EQP-005", 3), ("EQP-008", 2), ("EQP-011", 6),
                ("EQP-010", 1), ("EQP-009", 2), ("EQP-012", 3), ("EQP-014", 1), ("EQP-015", 2)],
    "FAB-004": [("EQP-004", 2), ("EQP-002", 2), ("EQP-005", 4), ("EQP-008", 4), ("EQP-011", 10),
                ("EQP-010", 2), ("EQP-009", 3), ("EQP-012", 6), ("EQP-014", 2), ("EQP-015", 4),
                ("EQP-016", 1)],
    "FAB-005": [("EQP-003", 1), ("EQP-002", 1), ("EQP-005", 2), ("EQP-011", 4), ("EQP-007", 3),
                ("EQP-009", 2), ("EQP-013", 2)],
}
PECAS_BOM = {
    "PEC-001": [("M032", 24)], "PEC-002": [("M031", 0.6)], "PEC-003": [("M016", 1)],
    "PEC-004": [("M017", 10)], "PEC-005": [("M014", 1)], "PEC-006": [("M011", 1)],
    "PEC-007": [("M010", 1)], "PEC-008": [("M013", 1)],
    "PEC-009": [("M001", 30), ("M008", 12), ("M023", 1)], "PEC-010": [("M003", 45), ("M022", 2)],
    "PEC-011": [("M026", 1)], "PEC-012": [("M028", 1), ("M030", 6), ("M029", 20), ("M027", 1)],
}
bom = defaultdict(list)
for cod, desc, tipo, preco, peso, cv, prazo in PRODUTOS:
    if tipo == "Equipamento":
        itens = [("M001", .45 * peso), ("M003", .20 * peso), ("M005", .15 * peso), ("M006", .08 * peso),
                 ("M022", .012 * peso), ("M023", .015 * peso), ("M019", .004 * peso),
                 ("M020", .003 * peso), ("M025", -(-peso // 40))]
        if cv:
            itens += [(MOTOR_CV[cv], 1), ("M015", 4), ("M014", 2), ("M029", 15), ("M030", 1)]
        if cv == 30:
            itens.append(("M027", 1))
        if cod == "EQP-005":
            itens += [("M016", 26), ("M017", 80)]
        if cod in ("EQP-003", "EQP-004"):
            itens += [("M032", 24 if cod == "EQP-003" else 48), ("M031", 1.2)]
        if cod == "EQP-009":
            itens.append(("M026", 3))
        if cod == "EQP-014":
            itens.append(("M026", 4))
        if cod == "EQP-016":
            itens.append(("M007", 4))
        bom[cod] = [(m, round(q, 2)) for m, q in itens]
    elif tipo == "Peça de reposição":
        bom[cod] = PECAS_BOM[cod]
    else:
        bom[cod] = COMPOSICAO_FABRICA[cod]

MAO_OBRA_KG = 12.0
custo = {}
for cod, desc, tipo, preco, peso, cv, prazo in sorted(PRODUTOS, key=lambda p: p[2] == "Fábrica completa"):
    if tipo == "Fábrica completa":
        custo[cod] = r2(sum(custo[e] * q for e, q in bom[cod]) * 1.06)  # +6% montagem e start-up
    else:
        mat = sum(MAT[m][4] * q for m, q in bom[cod])
        mo = MAO_OBRA_KG * peso if tipo == "Equipamento" else 0.08 * mat
        custo[cod] = r2(mat + mo)

produtos = []
for cod, desc, tipo, preco, peso, cv, prazo in PRODUTOS:
    produtos.append({
        "codigo": cod, "descricao": desc, "tipo": tipo,
        "ncm": NCM_PECA.get(cod, "8436.10.00" if tipo != "Peça de reposição" else "8436.99.00"),
        "unidade": "un" if cod != "PEC-003" else "m",
        "preco_tabela": float(preco), "custo_padrao": custo[cod],
        "margem_bruta_pct": r2((preco - custo[cod]) / preco * 100),
        "peso_kg": float(peso), "potencia_motor_cv": cv or None,
        "prazo_fabricacao_dias": prazo,
    })
prod_by = {p["codigo"]: p for p in produtos}

lista_materiais = []
for cod, itens in bom.items():
    for comp, q in itens:
        if comp in MAT:
            lista_materiais.append({"produto_codigo": cod, "componente_codigo": comp,
                                    "componente_descricao": MAT[comp][1], "componente_tipo": "Material",
                                    "quantidade": q, "unidade": MAT[comp][2]})
        else:
            lista_materiais.append({"produto_codigo": cod, "componente_codigo": comp,
                                    "componente_descricao": prod_by[comp]["descricao"],
                                    "componente_tipo": "Equipamento", "quantidade": q, "unidade": "un"})

# --------------------------------------------------------------------------- #
# pedidos de venda
# --------------------------------------------------------------------------- #
SAZONAL = {1: .8, 2: .85, 3: 1.0, 4: 1.1, 5: 1.15, 6: 1.15, 7: 1.1, 8: 1.05, 9: 1.0, 10: 1.0, 11: .9, 12: .75}
PECAS = [p for p in produtos if p["tipo"] == "Peça de reposição"]
EQUIPS = [p for p in produtos if p["tipo"] == "Equipamento"]
FABS = [p for p in produtos if p["tipo"] == "Fábrica completa"]
PESO_FAB = {"FAB-001": 4, "FAB-002": 4, "FAB-003": 2.5, "FAB-004": 0.8, "FAB-005": 2}

pedidos_tmp = []


def escolher_cliente(data, tipo):
    elegiveis = [c for c in clientes if c["data_cadastro"] <= data]
    pesos = []
    for c in elegiveis:
        w = {"Pequeno": 1, "Médio": 2, "Grande": 3}[c["porte"]]
        if tipo == "Fábrica" and c["porte"] == "Pequeno":
            w = .3
        if c["pais"] != "Brasil":
            w = 0 if tipo == "Peças" else .8
        if c["cliente_id"] == dup_cli["cliente_id"] and data < dt.date(2026, 4, 14):
            w = 0
        pesos.append(w)
    return random.choices(elegiveis, pesos)[0]


def criar_pedido(tipo, data):
    cli = escolher_cliente(data, tipo)
    itens = []
    if tipo == "Peças":
        for p in random.sample(PECAS, random.randint(1, 4)):
            q = random.randint(1, 6) if p["preco_tabela"] < 5000 else random.randint(1, 2)
            if p["codigo"] == "PEC-003":
                q = random.choice([10, 15, 20, 26, 30])
            itens.append((p, q))
        desc = random.choice([0, 0, 0, 2, 3, 5])
        cond = random.choices(["À vista (PIX)", "28 dias", "28/56 dias"], [.35, .4, .25])[0]
    elif tipo == "Equipamentos":
        for p in random.sample(EQUIPS, random.choices([1, 2, 3], [.55, .3, .15])[0]):
            itens.append((p, random.choices([1, 2, 3], [.7, .22, .08])[0]))
        if random.random() < .3:
            p = random.choice(PECAS)
            itens.append((p, random.randint(1, 3)))
        desc = random.choice([0, 2, 3, 5, 5, 7, 8])
        cond = random.choices(["30/60/90 dias", "Entrada 30% + saldo na entrega", "Cartão BNDES",
                               "28/56 dias"], [.35, .3, .15, .2])[0]
    else:
        fab = random.choices(FABS, [PESO_FAB[f["codigo"]] for f in FABS])[0]
        itens.append((fab, 1))
        if random.random() < .35:
            for p in random.sample(EQUIPS, random.randint(1, 2)):
                itens.append((p, 1))
        desc = random.choice([3, 5, 6, 8, 10, 12])
        cond = random.choices(["Entrada 30% + 40% na entrega + 30% em 30 dias",
                               "FINAME (20% entrada + 80% banco)", "Entrada 30% + saldo na entrega"],
                              [.4, .4, .2])[0]
    if cli["pais"] != "Brasil":
        cond = "Pagamento antecipado (câmbio)"
    linhas = []
    for p, q in itens:
        preco = p["preco_tabela"]
        if p["tipo"] == "Fábrica completa":  # projeto personalizado: preço varia
            preco = round(preco * random.uniform(.92, 1.12) / 100) * 100
        if data.year == 2026:
            preco = round(preco * 1.06, 2)  # reajuste de tabela em janeiro/2026
        linhas.append({"produto_codigo": p["codigo"], "descricao": p["descricao"], "quantidade": q,
                       "preco_unitario": r2(preco), "desconto_pct": float(desc),
                       "valor_total": r2(q * preco * (1 - desc / 100))})
    prazo = max(prod_by[l["produto_codigo"]]["prazo_fabricacao_dias"] for l in linhas) + random.randint(0, 15)
    prevista = util(data + dias(prazo))
    status, data_fat = None, None
    if random.random() < .04:
        status = "Cancelado"
    elif data > FIM - dias(20) and random.random() < .35 and not cond.startswith("Pagamento antecipado"):
        status = "Aguardando aprovação de crédito"
    else:
        atraso = random.choices([random.randint(-5, 0), random.randint(1, 10), random.randint(11, 35)],
                                [.6, .3, .1])[0]
        if tipo == "Peças":
            atraso = min(atraso, 3)
        real = util(prevista + dias(atraso))
        if real <= FIM:
            status, data_fat = "Faturado", max(real, data)
        else:
            status = "Em produção"
    bruto = r2(sum(l["quantidade"] * l["preco_unitario"] for l in linhas))
    total = r2(sum(l["valor_total"] for l in linhas))
    pedidos_tmp.append({
        "data_pedido": data, "cliente_id": cli["cliente_id"], "vendedor_id": cli["vendedor_id"],
        "tipo_pedido": tipo, "condicao_pagamento": cond, "valor_bruto": bruto,
        "desconto_pct": float(desc), "valor_desconto": r2(bruto - total), "valor_total": total,
        "data_entrega_prevista": prevista, "data_faturamento": data_fat, "status": status,
        "_itens": linhas,
    })


for m in meses(dt.date(2024, 7, 1)):  # 2º semestre de 2024 forma a carteira que fatura em 2025
    fator = SAZONAL[m.month] * (1.12 if m.year == 2026 else 1.0)
    fm = min(fim_do_mes(m), FIM)
    n_pec = max(2, int(random.gauss(9 * fator, 2) + .5)) if m.year > 2024 else 0
    n_eqp = max(1, int(random.gauss(4 * fator, 1.3) + .5))
    n_fab = random.choices([0, 1, 2, 3], [.32 / fator, .45, .2 * fator, .04 * fator])[0]
    for tipo, n in (("Peças", n_pec), ("Equipamentos", n_eqp), ("Fábrica", n_fab)):
        for _ in range(n):
            criar_pedido(tipo, entre(m, fm))

pedidos_tmp.sort(key=lambda p: p["data_pedido"])
pedidos_venda, itens_pedido_venda = [], []
seq_ano = defaultdict(int)
for p in pedidos_tmp:
    seq_ano[p["data_pedido"].year] += 1
    p["numero_pedido"] = f"PV-{p['data_pedido'].year % 100}-{seq_ano[p['data_pedido'].year]:04d}"

# notas fiscais de saída em ordem de faturamento
faturados = sorted([p for p in pedidos_tmp if p["status"] == "Faturado"],
                   key=lambda p: (p["data_faturamento"], p["numero_pedido"]))
nf_saida, nf_num = [], 18430
for p in faturados:
    nf_num += 1
    p["numero_nf"] = nf_num
    cli = cli_by_id[p["cliente_id"]]
    if cli["pais"] != "Brasil":
        cfop, aliq = "7101", 0.0
    elif cli["uf"] == "MG":
        cfop, aliq = "5101", 8.8
    else:
        cfop, aliq = "6101", 5.6
    nf_saida.append({
        "numero_nf": nf_num, "serie": 1, "data_emissao": p["data_faturamento"],
        "pedido_venda": p["numero_pedido"], "cliente_id": p["cliente_id"], "cfop": cfop,
        "valor_produtos": p["valor_total"], "aliquota_icms_efetiva_pct": aliq,
        "valor_icms": r2(p["valor_total"] * aliq / 100), "valor_ipi": 0.0,
        "valor_total_nf": p["valor_total"],
    })

for p in pedidos_tmp:
    for i, l in enumerate(p.pop("_itens"), 1):
        itens_pedido_venda.append({"numero_pedido": p["numero_pedido"], "item": i, **l})
    pedidos_venda.append({
        "numero_pedido": p["numero_pedido"], "data_pedido": p["data_pedido"],
        "cliente_id": p["cliente_id"], "vendedor_id": p["vendedor_id"], "tipo_pedido": p["tipo_pedido"],
        "condicao_pagamento": p["condicao_pagamento"], "valor_bruto": p["valor_bruto"],
        "desconto_pct": p["desconto_pct"], "valor_desconto": p["valor_desconto"],
        "valor_total": p["valor_total"], "data_entrega_prevista": p["data_entrega_prevista"],
        "data_faturamento": p["data_faturamento"], "numero_nf": p.get("numero_nf"), "status": p["status"],
    })

# --------------------------------------------------------------------------- #
# contas a receber
# --------------------------------------------------------------------------- #
contas_receber, extrato_ev = [], []
nosso = 50000000


def parcelas_venda(p):
    """(percentual, vencimento, pagador, forma) de cada parcela."""
    c, dp, df = p["condicao_pagamento"], p["data_pedido"], p["data_faturamento"]
    cli = cli_by_id[p["cliente_id"]]["razao_social"]
    if c == "Pagamento antecipado (câmbio)":
        return [(100, util(dp + dias(7)), cli, "Câmbio")]
    entrada = []
    if c.startswith("Entrada 30%"):
        entrada = [(30, util(dp + dias(3)), cli, "PIX")]
    elif c.startswith("FINAME"):
        entrada = [(20, util(dp + dias(5)), cli, "PIX")]
    if df is None:
        return entrada
    if c == "À vista (PIX)":
        return [(100, df, cli, "PIX")]
    if c == "28 dias":
        return [(100, util(df + dias(28)), cli, "Boleto")]
    if c == "28/56 dias":
        return [(50, util(df + dias(28)), cli, "Boleto"), (50, util(df + dias(56)), cli, "Boleto")]
    if c == "30/60/90 dias":
        return [(100 / 3, util(df + dias(d)), cli, "Boleto") for d in (30, 60, 90)]
    if c == "Cartão BNDES":
        return [(100, util(df + dias(30)), "Banco emissor do Cartão BNDES", "TED")]
    if c == "Entrada 30% + saldo na entrega":
        return entrada + [(70, df, cli, "Boleto")]
    if c.startswith("Entrada 30% + 40%"):
        return entrada + [(40, df, cli, "Boleto"), (30, util(df + dias(30)), cli, "Boleto")]
    if c.startswith("FINAME"):
        return entrada + [(80, util(df + dias(45)), "Banco repassador (FINAME)", "TED")]
    raise ValueError(c)


for p in pedidos_venda:
    if p["status"] in ("Cancelado", "Aguardando aprovação de crédito"):
        continue
    parcs = parcelas_venda(p)
    if not parcs:
        continue
    perfil = perfil_pagador[p["cliente_id"]]
    total, acumulado = p["valor_total"], 0.0
    for k, (pct, venc, pagador, forma) in enumerate(parcs, 1):
        valor = r2(total * pct / 100) if k < len(parcs) else r2(total - acumulado)
        # quando a nota sai, as parcelas são todas lançadas; antes disso só a entrada
        acumulado = r2(acumulado + valor)
        if pagador.startswith("Banco") or forma == "Câmbio":
            pag = venc if forma != "Câmbio" else util(venc - dias(random.randint(0, 2)), True)
            juros = 0.0
        else:
            sorte = random.random()
            no_prazo, atrasa = {"Bom": (.92, .08), "Médio": (.70, .25), "Ruim": (.45, .35)}[perfil]
            if sorte < no_prazo:
                pag = util(venc - dias(random.randint(0, 2)), True) if forma == "Boleto" else venc
                juros = 0.0
            elif sorte < no_prazo + atrasa:
                atraso = random.randint(*{"Bom": (1, 15), "Médio": (3, 45), "Ruim": (10, 90)}[perfil])
                pag = util(venc + dias(atraso))
                juros = r2(valor * (.02 + .01 * (pag - venc).days / 30)) if random.random() < .7 else 0.0
            else:
                pag, juros = None, 0.0  # inadimplente
        if pag and pag > FIM:
            pag, juros = None, 0.0
        if pag:
            status = "Pago com atraso" if pag > venc else "Pago"
        else:
            status = "Vencido" if venc < HOJE else "A vencer"
        nn = None
        if forma == "Boleto":
            nosso += 1
            nn = str(nosso)
        cr = {
            "titulo_id": f"CR{len(contas_receber) + 1:06d}", "numero_pedido": p["numero_pedido"],
            "numero_nf": p["numero_nf"], "cliente_id": p["cliente_id"], "pagador": pagador,
            "parcela": f"{k}/{len(parcs)}",
            "data_emissao": p["data_faturamento"] or p["data_pedido"], "data_vencimento": venc,
            "valor": valor, "forma_recebimento": forma, "nosso_numero": nn,
            "data_pagamento": pag, "valor_juros_multa": juros,
            "valor_recebido": r2(valor + juros) if pag else None, "status": status,
        }
        contas_receber.append(cr)
        if pag:
            nome_b = sem_acento(pagador).upper()
            if forma == "Boleto":
                credito, hist, doc = util(pag + UM), f"LIQ COBRANCA {nn}", nn
            elif forma == "PIX":
                credito, hist, doc = pag, f"PIX REC {nome_b[:24]}", "PIX"
            elif forma == "Câmbio":
                credito, hist, doc = pag, f"CAMBIO EXPORTACAO {nome_b[:18]}", f"CONTR {random.randint(100000, 999999)}"
            elif pagador.startswith("Banco emissor"):
                credito, hist, doc = pag, "CRED CARTAO BNDES", "TED"
            else:
                credito, hist, doc = pag, "TED REC BANCO REPASSADOR FINAME", "TED"
            if credito <= FIM:
                extrato_ev.append((credito, 0, hist, doc, r2(valor + juros)))
            else:
                ARMADILHAS.append(f"contas_receber: {cr['titulo_id']} pago em {pag} por boleto, "
                                  f"crédito só cai em {credito} (fora do extrato).")

# crédito em trânsito: o último boleto pago na última semana passa a ser pago em 30/11,
# e o banco só credita em 01/12 (fora do extrato). Não usa sorteio, então o resto da base não muda.
_ult = max((c for c in contas_receber if c["forma_recebimento"] == "Boleto" and c["data_pagamento"]
            and c["data_pagamento"] >= FIM - dias(7)), key=lambda c: (c["data_pagamento"], c["titulo_id"]), default=None)
if _ult:
    extrato_ev[:] = [e for e in extrato_ev if e[2] != f"LIQ COBRANCA {_ult['nosso_numero']}"]
    _ult["valor_recebido"] = r2(_ult["valor_recebido"] - _ult["valor_juros_multa"])
    _ult["valor_juros_multa"] = 0.0
    _ult["data_pagamento"] = FIM
    _ult["status"] = "Pago com atraso" if FIM > _ult["data_vencimento"] else "Pago"
    ARMADILHAS.append(f"contas_receber: {_ult['titulo_id']} pago em {FIM} por boleto, crédito só cai em "
                      f"{util(FIM + UM)} (fora do extrato).")

# --------------------------------------------------------------------------- #
# compras: cotações, pedidos, NF-e de entrada
# --------------------------------------------------------------------------- #
CAT_PESO = {"Aço": 45, "Motores": 15, "Transmissão": 10, "Elétrica": 12, "Consumíveis": 8,
            "Tintas": 5, "Fixação": 5}
fat_mes = defaultdict(float)
for n in nf_saida:
    fat_mes[n["data_emissao"].strftime("%Y-%m")] += n["valor_total_nf"]
_fat25 = [v for k, v in fat_mes.items() if k >= "2025"]
media_fat = sum(_fat25) / max(1, len(_fat25))


def inflator(d, cat):
    anos = (d - dt.date(2025, 1, 1)).days / 365
    return 1 + (.07 if cat == "Aço" else .04) * anos


def qtd_material(un):
    return {"kg": random.randrange(500, 6001, 50), "un": random.randint(1, 12),
            "m": random.randrange(20, 201, 5), "L": random.choice([18, 36, 54, 108, 180]),
            "m³": random.randrange(10, 61, 5), "m²": random.randrange(5, 41)}[un]


cod_forn = {}


def codigo_fornecedor(fid, mat):
    if (fid, mat) not in cod_forn:
        pre = sem_acento(forn_by_id[fid]["razao_social"]).upper()[:3]
        cod_forn[(fid, mat)] = f"{pre}{random.randint(10000, 99999)}"
    return cod_forn[(fid, mat)]


UF_IBGE = {"MG": "31", "SP": "35", "SC": "42", "GO": "52", "PR": "41"}


def chave_nfe(uf, data, cnpj, serie, numero):
    base = (UF_IBGE[uf] + data.strftime("%y%m") + so_digitos(cnpj) + "55" + f"{serie:03d}"
            + f"{numero:09d}" + "1" + f"{random.randint(0, 99999999):08d}")
    pesos = [2, 3, 4, 5, 6, 7, 8, 9]
    s = sum(int(d) * pesos[i % 8] for i, d in enumerate(reversed(base)))
    r = s % 11
    return base + str(0 if r < 2 else 11 - r)


NCM_MAT = {"Aço": "72085100", "Motores": "85015210", "Transmissão": "84829900", "Tintas": "32089010",
           "Fixação": "73181500", "Consumíveis": "72292000", "Elétrica": "85371090"}
IPI = {"Aço": 0.0, "Motores": 0.0, "Transmissão": 5.0, "Tintas": 3.25, "Fixação": 6.5,
       "Consumíveis": 3.25, "Elétrica": 5.0}
pedidos_compra, itens_pedido_compra, cotacoes = [], [], []
nf_entrada, nf_entrada_itens, xmls = [], [], []
num_nf_forn = {f["fornecedor_id"]: random.randint(1200, 85000) for f in fornecedores}
seq_pc = defaultdict(int)
compras_tmp = []
for m in meses():
    fm = min(fim_do_mes(m), FIM)
    alvo = .45 * (.5 * fat_mes.get(m.strftime("%Y-%m"), media_fat) + .5 * media_fat)
    gasto = 0.0
    while gasto < alvo:
        cat = random.choices(list(CAT_PESO), list(CAT_PESO.values()))[0]
        data = entre(m, fm)
        mats = [x for x in MATERIAIS if x[3] == cat]
        escolhidos = random.sample(mats, min(len(mats), random.randint(1, 4)))
        linhas = [(x, qtd_material(x[2])) for x in escolhidos]
        base_total = sum(x[4] * inflator(data, cat) * q for x, q in linhas)
        candidatos = forn_cat[cat]
        cot = None
        if len(candidatos) > 1 and random.random() < .45:
            cot = [(f, r2(base_total * random.uniform(.93, 1.10)),
                    f["prazo_entrega_dias"] + random.randint(-2, 5)) for f in candidatos]
            mais_barato = min(cot, key=lambda c: c[1])
            if random.random() < .2:
                escolhido = min(cot, key=lambda c: c[2])
                motivo = "Menor prazo de entrega" if escolhido is not mais_barato else "Menor preço"
            else:
                escolhido, motivo = mais_barato, "Menor preço"
            forn = escolhido[0]
            fator_preco = escolhido[1] / base_total
        else:
            forn = random.choice(candidatos)
            fator_preco = random.uniform(.96, 1.06)
        compras_tmp.append((data, forn, linhas, fator_preco, cot, motivo if cot else None))
        gasto += base_total * fator_preco

compras_tmp.sort(key=lambda c: c[0])
for data, forn, linhas, fator_preco, cot, motivo in compras_tmp:
    seq_pc[data.year] += 1
    num = f"PC-{data.year % 100}-{seq_pc[data.year]:04d}"
    cat = forn["categoria"]
    itens = []
    for i, (x, q) in enumerate(linhas, 1):
        pu = r2(x[4] * inflator(data, cat) * fator_preco)
        itens.append({"numero_pedido": num, "item": i, "material_codigo": x[0], "descricao": x[1],
                      "unidade": x[2], "quantidade": q, "preco_unitario": pu, "valor_total": r2(pu * q)})
    total = r2(sum(i["valor_total"] for i in itens))
    prazo = forn["prazo_entrega_dias"] + random.randint(-1, 6)
    prevista = util(data + dias(prazo))
    if cot:
        for f, v, pz in cot:
            cotacoes.append({"cotacao_id": f"COT{len(cotacoes) + 1:05d}", "numero_pedido_compra": num,
                             "data_cotacao": util(data - dias(random.randint(2, 6)), True),
                             "fornecedor_id": f["fornecedor_id"], "valor_total_cotado": v,
                             "prazo_entrega_dias": pz, "condicao_pagamento": f["condicao_pagamento"],
                             "escolhida": "Sim" if f is forn else "Não",
                             "motivo_escolha": motivo if f is forn else None})
    recebido = prevista <= FIM - dias(2)
    parcial = recebido and random.random() < .04
    status = ("Recebido parcialmente" if parcial else "Recebido") if recebido else "Aguardando entrega"
    pc = {"numero_pedido": num, "data_pedido": data, "fornecedor_id": forn["fornecedor_id"],
          "comprador_matricula": comprador["matricula"], "condicao_pagamento": forn["condicao_pagamento"],
          "data_entrega_prevista": prevista, "valor_total": total, "status": status, "chave_nfe": None}
    pedidos_compra.append(pc)
    itens_pedido_compra.extend(itens)
    if not recebido:
        continue
    # ---- NF-e do fornecedor
    nf_itens = []
    divergencia = None if parcial else (random.random() < .07)
    tipo_div = random.choice(["preco", "quantidade", "item_extra"]) if divergencia else None
    alvo_div = random.randrange(len(itens))
    for k, it in enumerate(itens):
        q, pu = it["quantidade"], it["preco_unitario"]
        if parcial and k == 0:
            q = round(q * random.uniform(.5, .7)) or 1
        if tipo_div == "preco" and k == alvo_div:
            pu = r2(pu * random.uniform(1.03, 1.09))
        if tipo_div == "quantidade" and k == alvo_div:
            q = q + max(1, round(q * random.uniform(.05, .15))) * random.choice([-1, 1])
        nf_itens.append((it["material_codigo"], q, pu))
    if tipo_div == "item_extra":
        x = random.choice([m for m in MATERIAIS if m[3] == cat and m[0] not in {i[0] for i in nf_itens}]
                          or [MAT["M025"]])
        nf_itens.append((x[0], qtd_material(x[2]) if x[2] != "kg" else 50, r2(x[4] * inflator(data, cat))))
    emissao = util(prevista - dias(random.randint(1, 3)), True)
    emissao = max(emissao, data)
    entrada = util(emissao + dias(random.randint(0, 3)))
    num_nf_forn[forn["fornecedor_id"]] += random.randint(3, 60)
    nnf = num_nf_forn[forn["fornecedor_id"]]
    chave = chave_nfe(forn["uf"], emissao, forn["cnpj"], 1, nnf)
    pc["chave_nfe"] = chave
    vprod = r2(sum(q * pu for _, q, pu in nf_itens))
    vipi = r2(vprod * IPI[cat] / 100)
    vfrete = r2(vprod * random.uniform(.01, .03)) if random.random() < .2 else 0.0
    aliq_icms = 18.0 if forn["uf"] == "MG" else 12.0
    vicms = r2(vprod * aliq_icms / 100)
    vnf = r2(vprod + vipi + vfrete)
    nf = {"chave_acesso": chave, "numero_nf": nnf, "serie": 1, "fornecedor_id": forn["fornecedor_id"],
          "cnpj_emitente": forn["cnpj"], "data_emissao": emissao, "data_entrada": entrada,
          "numero_pedido_compra": num, "cfop": "5101" if forn["uf"] == "MG" else "6101",
          "valor_produtos": vprod, "valor_ipi": vipi, "valor_frete": vfrete, "valor_icms": vicms,
          "valor_total_nf": vnf, "arquivo_xml": f"xml_nfe_entrada/{chave}-nfe.xml"}
    nf_entrada.append(nf)
    det = []
    for k, (mc, q, pu) in enumerate(nf_itens, 1):
        cprod = codigo_fornecedor(forn["fornecedor_id"], mc)
        xprod = sem_acento(MAT[mc][1]).upper()
        linha = {"chave_acesso": chave, "item": k, "codigo_produto_fornecedor": cprod,
                 "descricao": xprod, "ncm": NCM_MAT[MAT[mc][3]],
                 "cfop": nf["cfop"], "unidade": MAT[mc][2].upper(), "quantidade": q,
                 "valor_unitario": pu, "valor_total": r2(q * pu)}
        nf_entrada_itens.append(linha)
        det.append(linha)
    xmls.append((nf, forn, det, aliq_icms))
    if tipo_div:
        ARMADILHAS.append(f"nf_entrada: NF {nnf} ({forn['razao_social']}) diverge do pedido {num}: "
                          + {"preco": "preço unitário acima do pedido",
                             "quantidade": "quantidade faturada diferente da pedida",
                             "item_extra": "item cobrado que não estava no pedido"}[tipo_div] + ".")
    if parcial:
        ARMADILHAS.append(f"pedidos_compra: {num} recebido parcialmente (NF {nnf}), saldo ainda pendente.")

# --------------------------------------------------------------------------- #
# contas a pagar
# --------------------------------------------------------------------------- #
contas_pagar = []


def lancar_pagar(forn_id, documento, categoria, centro, emissao, venc, valor, origem, forma=None):
    venc = util(venc)
    valor = r2(valor)
    forma = forma or ("Boleto" if random.random() < .85 else "PIX")
    pag, juros = venc, 0.0
    if venc > FIM:
        pag = None
    else:
        s = random.random()
        if s < .04 and origem not in ("Folha", "Tributo"):
            pag = util(venc + dias(random.randint(1, 10)))
            juros = r2(valor * (.02 + .00033 * (pag - venc).days))
        elif s < .05 and origem == "Despesa recorrente":
            pag = None  # esquecida
        if pag and pag > FIM:
            pag, juros = None, 0.0
    status = ("Pago com atraso" if pag and pag > venc else "Pago") if pag else (
        "Vencido" if venc < HOJE else "A pagar")
    cp = {"titulo_id": f"CP{len(contas_pagar) + 1:06d}", "fornecedor_id": forn_id,
          "fornecedor": forn_by_id[forn_id]["razao_social"], "documento": documento,
          "categoria": categoria, "centro_custo": centro, "origem": origem,
          "data_emissao": emissao, "data_vencimento": venc, "valor": valor,
          "forma_pagamento": forma, "data_pagamento": pag, "valor_juros_multa": juros,
          "valor_pago": r2(valor + juros) if pag else None, "status": status}
    contas_pagar.append(cp)
    return cp


DIAS_COND = {"28 dias": [28], "28/56 dias": [28, 56], "30/60/90 dias": [30, 60, 90], "À vista": [0]}
for nf in nf_entrada:
    forn = forn_by_id[nf["fornecedor_id"]]
    prazos = DIAS_COND[forn["condicao_pagamento"]]
    acum = 0.0
    for k, d in enumerate(prazos, 1):
        v = r2(nf["valor_total_nf"] / len(prazos)) if k < len(prazos) else r2(nf["valor_total_nf"] - acum)
        acum = r2(acum + v)
        lancar_pagar(forn["fornecedor_id"], f"NF {nf['numero_nf']} parc. {k}/{len(prazos)}",
                     "Matéria-prima e insumos", "Produção", nf["data_emissao"],
                     nf["data_emissao"] + dias(d), v, "NF-e de entrada",
                     "PIX" if d == 0 else "Boleto")

ativos_no_mes = lambda m: [f for f in funcionarios if f["data_admissao"] <= fim_do_mes(m)
                           and (f["data_desligamento"] is None or f["data_desligamento"] >= m)]
fat_tri = defaultdict(float)
for m in meses():
    pm = prox_mes(m)
    ref = m.strftime("%m/%Y")
    fat = fat_mes.get(m.strftime("%Y-%m"), 0.0)
    fat_br = sum(n["valor_total_nf"] for n in nf_saida
                 if n["data_emissao"].strftime("%Y-%m") == m.strftime("%Y-%m") and n["cfop"] != "7101")
    fat_tri[(m.year, (m.month - 1) // 3)] += fat
    folha = sum(f["salario_base"] for f in ativos_no_mes(m))
    prod = 1 + .4 * (fat / media_fat - 1) if media_fat else 1
    lancar_pagar(FS["Energia elétrica"]["fornecedor_id"], f"Fatura energia {ref}", "Energia elétrica",
                 "Produção", pm, dia_do_mes(pm, 12), random.uniform(19000, 30000) * max(.8, min(1.3, prod)),
                 "Despesa recorrente")
    lancar_pagar(FS["Água e esgoto"]["fornecedor_id"], f"Conta de água {ref}", "Água e esgoto",
                 "Administrativo", pm, dia_do_mes(pm, 15), random.uniform(700, 1300), "Despesa recorrente")
    lancar_pagar(FS["Telefonia e internet"]["fornecedor_id"], f"Fatura {ref}", "Telefonia e internet",
                 "Administrativo", m, dia_do_mes(m, 10), 649.90, "Despesa recorrente")
    lancar_pagar(FS["Contabilidade"]["fornecedor_id"], f"Honorários {ref}", "Contabilidade",
                 "Administrativo", m, dia_do_mes(m, 10), 4800 if m.year == 2025 else 5150, "Despesa recorrente")
    if m.month >= 3:
        lancar_pagar(FS["Seguros"]["fornecedor_id"], f"Apólice patrimonial {m.year} parc. {m.month - 2}/10",
                     "Seguros", "Administrativo", dt.date(m.year, 3, 1), dia_do_mes(m, 18),
                     2380 if m.year == 2025 else 2540, "Despesa recorrente")
    for _ in range(random.randint(1, 3)):
        e = entre(m, fim_do_mes(m))
        lancar_pagar(FS["Manutenção de máquinas"]["fornecedor_id"], f"NFS-e {random.randint(1000, 9999)}",
                     "Manutenção de máquinas", "Produção", e, e + dias(28), random.uniform(1200, 9000),
                     "Despesa recorrente")
    lancar_pagar(FS["Combustível"]["fornecedor_id"], f"Fatura frota {ref}", "Combustível", "Montagem externa",
                 pm, dia_do_mes(pm, 20), random.uniform(6000, 14000), "Despesa recorrente")
    lancar_pagar(FS["Fretes sobre vendas"]["fornecedor_id"], f"Fatura CT-e {ref}", "Fretes sobre vendas",
                 "Comercial", pm, dia_do_mes(pm, 25), fat * random.uniform(.008, .015) + 1500,
                 "Despesa recorrente")
    lancar_pagar(FS["Viagens de montagem"]["fornecedor_id"], f"Hospedagem equipe {ref}", "Viagens de montagem",
                 "Montagem externa", pm, dia_do_mes(pm, 15), random.uniform(3500, 11000), "Despesa recorrente")
    lancar_pagar(FS["Saúde ocupacional"]["fornecedor_id"], f"Exames ocupacionais {ref}", "Saúde ocupacional",
                 "RH", pm, dia_do_mes(pm, 10), random.uniform(400, 2500), "Despesa recorrente")
    if m.month % 2 == 0:
        lancar_pagar(FS["Destinação de resíduos"]["fornecedor_id"], f"Coleta e destinação {ref}",
                     "Destinação de resíduos", "Produção", pm, dia_do_mes(pm, 15), random.uniform(1800, 4200),
                     "Despesa recorrente")
    # folha e tributos
    folha_id = fornecedores[-4]["fornecedor_id"]
    rfb, sef, fgts = (fornecedores[-3]["fornecedor_id"], fornecedores[-2]["fornecedor_id"],
                      fornecedores[-1]["fornecedor_id"])
    lancar_pagar(folha_id, f"Folha {ref}", "Salários", "Pessoal", fim_do_mes(m), quinto_dia_util(pm),
                 folha * .91, "Folha", "Transferência")
    lancar_pagar(fgts, f"FGTS {ref}", "FGTS", "Pessoal", fim_do_mes(m), dia_do_mes(pm, 20), folha * .08,
                 "Tributo", "Guia")
    lancar_pagar(rfb, f"DCTFWeb (INSS) {ref}", "INSS", "Pessoal", fim_do_mes(m), dia_do_mes(pm, 20),
                 folha * .278, "Tributo", "Guia")
    if m.month == 11:
        lancar_pagar(folha_id, f"13º salário {m.year} – 1ª parcela", "Salários", "Pessoal", m,
                     util(dt.date(m.year, 11, 28), True), folha * .5, "Folha", "Transferência")
    if m.month == 12:
        lancar_pagar(folha_id, f"13º salário {m.year} – 2ª parcela", "Salários", "Pessoal", m,
                     util(dt.date(m.year, 12, 19), True), folha * .5 * .91, "Folha", "Transferência")
    lancar_pagar(sef, f"ICMS {ref}", "ICMS", "Tributos", fim_do_mes(m), dia_do_mes(pm, 10),
                 max(0, fat_br * .068 - fat * .025), "Tributo", "Guia")
    lancar_pagar(rfb, f"PIS/COFINS {ref}", "PIS/COFINS", "Tributos", fim_do_mes(m), dia_do_mes(pm, 25),
                 fat_br * .0365, "Tributo", "Guia")
    if m.month in (3, 6, 9, 12):
        q = fat_tri[(m.year, (m.month - 1) // 3)]
        lancar_pagar(rfb, f"IRPJ/CSLL {(m.month - 1) // 3 + 1}º tri {m.year}", "IRPJ/CSLL", "Tributos",
                     fim_do_mes(m), util(fim_do_mes(pm), True), q * .026, "Tributo", "Guia")

# empréstimo de capital de giro: R$ 1,5 milhão em 24 parcelas (Price, 1,6% a.m.)
EMPRESTIMO = (dt.date(2025, 3, 10), 1500000.00, 0.016, 24)
_d0, _pv, _i, _n = EMPRESTIMO
_pmt = r2(_pv * _i / (1 - (1 + _i) ** -_n))
for k in range(1, _n + 1):
    lancar_pagar(FS["Empréstimos e financiamentos"]["fornecedor_id"], f"Capital de giro parc. {k}/{_n}",
                 "Empréstimos e financiamentos", "Financeiro", _d0, add_meses(_d0, k), _pmt, "Tributo", "Débito em conta")
extrato_ev.append((_d0, 0, "CRED EMPRESTIMO CAPITAL DE GIRO", "CONTRATO 4410", _pv))
# distribuição de lucros trimestral aos sócios
for ano, tri in [(2025, 2), (2025, 3), (2025, 4), (2026, 1), (2026, 2), (2026, 3)]:
    lancar_pagar(FS["Distribuição de lucros"]["fornecedor_id"], f"Lucros {tri}º tri {ano}",
                 "Distribuição de lucros", "Sócios", dt.date(ano, tri * 3, 28),
                 add_meses(dt.date(ano, tri * 3, 15), 1), 220000 if ano == 2025 else 260000,
                 "Tributo", "Transferência")

# boletos pagos em duplicidade
for cp in random.sample([c for c in contas_pagar if c["categoria"] in ("Manutenção de máquinas", "Combustível")
                         and c["status"] == "Pago"], 3):
    dup = dict(cp)
    dup["titulo_id"] = f"CP{len(contas_pagar) + 1:06d}"
    dup["data_pagamento"] = util(cp["data_pagamento"] + dias(random.randint(1, 6)))
    if dup["data_pagamento"] > FIM:
        dup["data_pagamento"] = cp["data_pagamento"]
    contas_pagar.append(dup)
    ARMADILHAS.append(f"contas_pagar: {dup['titulo_id']} é o mesmo documento de {cp['titulo_id']} "
                      f"({cp['documento']}, R$ {cp['valor']:.2f}) pago duas vezes.")

contas_pagar.sort(key=lambda c: (c["data_vencimento"], c["titulo_id"]))
for i, c in enumerate(contas_pagar, 1):
    old = c["titulo_id"]
    c["titulo_id"] = f"CP{i:06d}"
    ARMADILHAS[:] = [a.replace(old, f"@@{i}@@") if old in a else a for a in ARMADILHAS]
ARMADILHAS[:] = [__import__("re").sub(r"@@(\d+)@@", lambda mm: f"CP{int(mm.group(1)):06d}", a)
                 for a in ARMADILHAS]

for c in contas_pagar:
    if c["data_pagamento"]:
        nome_b = sem_acento(c["fornecedor"]).upper()
        if c["origem"] == "Folha":
            hist = "PAG FOLHA SALARIOS"
        elif c["categoria"] == "FGTS":
            hist = "PAG GUIA FGTS"
        elif c["categoria"] == "ICMS":
            hist = "PAG DAE ICMS MG"
        elif c["categoria"] == "Empréstimos e financiamentos":
            hist = "DEB PARCELA EMPRESTIMO 4410"
        elif c["categoria"] == "Distribuição de lucros":
            hist = "TED ENV DISTRIBUICAO LUCROS"
        elif c["origem"] == "Tributo":
            hist = "PAG DARF"
        elif c["forma_pagamento"] == "PIX":
            hist = f"PIX ENV {nome_b[:24]}"
        else:
            hist = f"PAG BOLETO {nome_b[:22]}"
        extrato_ev.append((c["data_pagamento"], 1, hist, c["documento"][:30], -c["valor_pago"]))

# --------------------------------------------------------------------------- #
# extrato bancário
# --------------------------------------------------------------------------- #
for m in meses():
    extrato_ev.append((util(dia_do_mes(m, 1)), 2, "TARIFA PACOTE SERVICOS PJ", "TARIFA", -189.90))
    liq = sum(1 for d, _, h, _, _ in extrato_ev if h.startswith("LIQ COBRANCA") and d.year == m.year
              and d.month == m.month)
    if liq:
        extrato_ev.append((util(fim_do_mes(m), True), 2, f"TARIFA LIQUIDACAO BOLETOS ({liq})", "TARIFA",
                           -r2(liq * 2.10)))
estranhos = [
    (dt.date(2025, 6, 17), 0, "DEPOSITO NAO IDENTIFICADO", "DEP", 4780.00),
    (dt.date(2026, 3, 9), 0, "PIX REC NAO IDENTIFICADO", "PIX", 12350.00),
    (dt.date(2026, 8, 21), 1, "PIX ENV REEMBOLSO DESPESAS", "PIX", -1863.40),
    (dt.date(2026, 10, 14), 0, "ESTORNO PAG BOLETO", "EST", 2954.12),
    (dt.date(2026, 11, 24), 0, "DEPOSITO NAO IDENTIFICADO", "DEP", 9100.00),
]
extrato_ev += estranhos
for d, _, h, _, v in estranhos:
    ARMADILHAS.append(f"extrato: lançamento sem título correspondente em {d} – {h} – R$ {v:.2f}.")

extrato_ev = [e for e in extrato_ev if e[0] >= dt.date(2025, 1, 1)]  # antes disso está no saldo inicial
extrato_ev.sort(key=lambda e: (e[0], e[1], e[2]))
# juros de cheque especial (8% a.m. sobre o saldo devedor diário), debitados no 1º dia útil do mês seguinte
_saldo, _neg, _i = EMPRESA["saldo_bancario_inicial"], defaultdict(float), 0
_dia = dt.date(2025, 1, 1)
while _dia <= FIM:
    while _i < len(extrato_ev) and extrato_ev[_i][0] == _dia:
        _saldo += extrato_ev[_i][4]
        _i += 1
    if _saldo < 0:
        _neg[(_dia.year, _dia.month)] += -_saldo * .08 / 30
    _dia += UM
for (a, mm), j in _neg.items():
    d = util(prox_mes(dt.date(a, mm, 1)))
    if d <= FIM:
        extrato_ev.append((d, 2, "JUROS CHEQUE ESPECIAL", "JUROS", -r2(j)))
        extrato_ev.append((d, 2, "IOF SOBRE SALDO DEVEDOR", "IOF", -r2(j * .05)))
extrato_ev.sort(key=lambda e: (e[0], e[1], e[2]))
saldo = EMPRESA["saldo_bancario_inicial"]
extrato = [{"data": dt.date(2024, 12, 31), "historico": "SALDO ANTERIOR", "documento": None,
            "valor": None, "saldo": saldo}]
minimo = (saldo, None)
for d, _, h, doc, v in extrato_ev:
    saldo = r2(saldo + v)
    extrato.append({"data": d, "historico": h, "documento": doc, "valor": v, "saldo": saldo})
    if saldo < minimo[0]:
        minimo = (saldo, d)

# --------------------------------------------------------------------------- #
# CRM, meio ambiente, licenças
# --------------------------------------------------------------------------- #
ORIGENS = ["Site (formulário)", "WhatsApp", "Indicação de cliente", "Feira agropecuária", "Instagram",
           "Prospecção ativa"]
INTERESSES = [("Peças de reposição", 3000, 25000, 0), ("Equipamento avulso", 15000, 180000, 0),
              ("Fábrica completa", 180000, 2600000, 1)]
leads = []
for i in range(320):
    data = entre(INICIO, FIM)
    interesse, vmin, vmax, fab = random.choices(INTERESSES, [.35, .4, .25])[0]
    cid, uf_v = random.choices(CIDADES, [c[3] for c in CIDADES])[0][:2], None
    cidade, uf = cid
    vend = next(c[2] for c in CIDADES if c[0] == cidade)
    idade = (FIM - data).days
    if idade < 20:
        etapa = random.choice(["Novo", "Novo", "Qualificado"])
    elif idade < 60:
        etapa = random.choices(["Qualificado", "Proposta enviada", "Negociação", "Perdido", "Ganho"],
                               [.2, .3, .2, .15, .15])[0]
    else:
        etapa = random.choices(["Proposta enviada", "Negociação", "Perdido", "Ganho"], [.08, .05, .55, .32])[0]
    perdido = etapa == "Perdido"
    cliente = None
    if etapa == "Ganho":
        cands = [c for c in clientes if c["uf"] == uf and c["data_cadastro"] <= FIM]
        cliente = random.choice(cands)["cliente_id"] if cands else None
    empresa = cli_by_id[cliente]["razao_social"] if cliente else razao_unica(
        random.choice(random.choice(list(SEGMENTOS.values()))))
    ult = min(FIM, data + dias(random.randint(0, min(idade, 120))))
    leads.append({
        "lead_id": f"L{i + 1:04d}", "data_entrada": data, "empresa": empresa, "contato": nome_pessoa(),
        "cidade": cidade, "uf": uf, "origem": random.choices(ORIGENS, [25, 30, 15, 12, 10, 8])[0],
        "interesse": interesse,
        "capacidade_desejada_t_h": random.choice([1, 2, 3, 5, 8, 10, 15, 20, 30]) if fab else None,
        "valor_estimado": float(round(random.uniform(vmin, vmax), -2)), "etapa": etapa,
        "vendedor_id": vend, "data_ultimo_contato": ult,
        "motivo_perda": random.choice(["Preço acima do concorrente", "Prazo de entrega", "Financiamento negado",
                                       "Projeto adiado pelo cliente", "Sem retorno do cliente",
                                       "Comprou equipamento usado"]) if perdido else None,
        "cliente_id": cliente,
    })

licencas = [
    ("Licença Ambiental Simplificada (LAS/RAS)", "LAS 0123/2023", "Secretaria Municipal de Meio Ambiente",
     dt.date(2023, 3, 14), dt.date(2033, 3, 14)),
    ("Auto de Vistoria do Corpo de Bombeiros (AVCB)", "AVCB 2022/04417", "Corpo de Bombeiros Militar de MG",
     dt.date(2022, 1, 20), dt.date(2027, 1, 20)),
    ("Alvará de localização e funcionamento", "ALV 2026/0456", "Prefeitura Municipal",
     dt.date(2026, 2, 10), dt.date(2027, 2, 10)),
    ("Outorga de uso de recursos hídricos – poço tubular", "Portaria 1234/2021", "IGAM",
     dt.date(2021, 6, 1), dt.date(2031, 6, 1)),
    ("Cadastro Técnico Federal (CTF/APP) – comprovante anual", "CTF 7654321", "IBAMA",
     dt.date(2026, 3, 30), dt.date(2027, 3, 31)),
    ("Certidão Negativa de Débitos Federais", "—", "Receita Federal / PGFN",
     dt.date(2026, 7, 15), dt.date(2027, 1, 11)),
    ("Certidão de Débitos Tributários Estaduais", "—", "SEF-MG", dt.date(2026, 9, 10), dt.date(2026, 12, 9)),
    ("Certificado de Regularidade do FGTS (CRF)", "—", "Caixa", dt.date(2026, 10, 20), dt.date(2026, 11, 18)),
    ("Certidão Negativa de Débitos Trabalhistas (CNDT)", "—", "Tribunal Superior do Trabalho",
     dt.date(2026, 8, 1), dt.date(2027, 1, 28)),
    ("Certidão Negativa de Débitos Municipais", "—", "Prefeitura Municipal",
     dt.date(2026, 6, 1), dt.date(2026, 11, 28)),
    ("Certificado digital e-CNPJ A1", "—", "Autoridade certificadora", dt.date(2026, 2, 5), dt.date(2027, 2, 5)),
    ("Cadastro no Cartão BNDES / credenciamento FINAME", "FINAME 98765", "BNDES",
     dt.date(2024, 5, 20), dt.date(2027, 5, 20)),
]


def situacao(venc):
    d = (venc - HOJE).days
    return ("Vencida" if d < 0 else "Vence em até 30 dias" if d <= 30 else
            "Vence em até 90 dias" if d <= 90 else "Em dia")


licencas_t = [{"licenca_id": f"LIC{i + 1:02d}", "documento": t, "numero": n, "orgao": o,
               "data_emissao": e, "data_validade": v, "situacao_em_02_12_2026": situacao(v)}
              for i, (t, n, o, e, v) in enumerate(licencas)]

condicionantes = [
    ("LIC01", "Apresentar relatório anual de gestão de resíduos sólidos", "Anual (até 31/03)",
     dt.date(2026, 3, 20), dt.date(2027, 3, 31)),
    ("LIC01", "Manter manifestos de transporte de resíduos (MTR) arquivados e disponíveis", "Contínua",
     dt.date(2026, 11, 18), None),
    ("LIC01", "Monitoramento de ruído no limite da propriedade", "Semestral",
     dt.date(2026, 5, 10), dt.date(2026, 11, 10)),
    ("LIC01", "Laudo de emissões atmosféricas da cabine de pintura", "Anual",
     dt.date(2025, 12, 15), dt.date(2026, 12, 15)),
    ("LIC01", "Limpeza da caixa separadora de água e óleo com comprovante", "Trimestral",
     dt.date(2026, 9, 5), dt.date(2026, 12, 5)),
    ("LIC01", "Manter cortina arbórea na divisa com a área residencial", "Contínua", dt.date(2026, 7, 2), None),
    ("LIC04", "Declarar volume anual captado no poço (horímetro e hidrômetro)", "Anual (até 31/01)",
     dt.date(2026, 1, 22), dt.date(2027, 1, 31)),
    ("LIC04", "Análise físico-química e bacteriológica da água do poço", "Semestral",
     dt.date(2026, 4, 8), dt.date(2026, 10, 8)),
    ("LIC05", "Entregar Relatório Anual de Atividades Potencialmente Poluidoras (RAPP)", "Anual (até 31/03)",
     dt.date(2026, 3, 30), dt.date(2027, 3, 31)),
]
responsaveis = ["Analista financeiro", "Assistente administrativo", "Diretor industrial"]
cond_t = []
for i, (lic, desc, per, ult, prox) in enumerate(condicionantes, 1):
    if prox is None:
        st = "Em dia"
    elif prox < HOJE:
        st = "Atrasada"
    elif (prox - HOJE).days <= 30:
        st = "Vence em até 30 dias"
    else:
        st = "Em dia"
    cond_t.append({"condicionante_id": f"CD{i:02d}", "licenca_id": lic, "descricao": desc,
                   "periodicidade": per, "ultimo_cumprimento": ult, "proximo_prazo": prox,
                   "responsavel_cargo": random.choice(responsaveis), "situacao_em_02_12_2026": st})

RESIDUOS = [  # resíduo, classe, unidade, faixa, destinação, destinador, frequência em dias
    ("Sucata metálica ferrosa", "Classe II B", "kg", (3000, 9000), "Reciclagem",
     "Reciclagem Metais Oeste Ltda.", 20),
    ("Borra de tinta e solvente", "Classe I", "kg", (80, 250), "Coprocessamento", "Ambiental Recicla Ltda.", 60),
    ("Óleo lubrificante usado", "Classe I", "L", (40, 200), "Rerrefino", "Ambiental Recicla Ltda.", 90),
    ("EPI, estopas e panos contaminados", "Classe I", "kg", (30, 120), "Coprocessamento",
     "Ambiental Recicla Ltda.", 60),
    ("Lâmpadas fluorescentes", "Classe I", "un", (10, 40), "Descontaminação e reciclagem",
     "Ambiental Recicla Ltda.", 120),
    ("Resíduo comum (refeitório e escritório)", "Classe II A", "kg", (200, 600), "Aterro sanitário",
     "Ambiental Recicla Ltda.", 15),
]
mtr = []
for res, classe, un, (a, b), dest, destinador, freq in RESIDUOS:
    d = INICIO + dias(random.randint(0, freq))
    while d <= FIM:
        d = util(d)
        mtr.append({"numero_mtr": f"{random.randint(2400000000, 2499999999)}", "data_emissao": d,
                    "residuo": res, "classe": classe, "quantidade": float(round(random.uniform(a, b))),
                    "unidade": un, "transportador": "Ambiental Recicla Ltda." if destinador.startswith("Amb")
                    else destinador, "destinador": destinador, "destinacao": dest,
                    "cdf_recebido": "Sim" if (FIM - d).days > 30 or random.random() < .5 else "Não"})
        d += dias(int(freq * random.uniform(.8, 1.25)))
mtr.sort(key=lambda r: r["data_emissao"])

estoque = []
consumo = defaultdict(float)
for it in itens_pedido_compra:
    consumo[it["material_codigo"]] += it["quantidade"]
for cod, desc, un, cat, cm in MATERIAIS:
    mensal = consumo[cod] / 23
    minimo_est = round(mensal * .8, 1 if un in ("kg", "m", "L", "m³", "m²") else 0)
    fator = random.choices([random.uniform(.1, .9), random.uniform(1.0, 3.0)], [.2, .8])[0]
    estoque.append({"material_codigo": cod, "descricao": desc, "unidade": un, "categoria": cat,
                    "custo_medio": r2(cm * inflator(FIM, cat)), "estoque_minimo": minimo_est,
                    "estoque_atual": round(minimo_est * fator, 1),
                    "consumo_medio_mensal": round(mensal, 1)})

# --------------------------------------------------------------------------- #
# monta tabelas
# --------------------------------------------------------------------------- #
tabela("clientes", clientes, "Cadastro de clientes no Brasil, Paraguai e Bolívia.")
tabela("fornecedores", fornecedores, "Fornecedores de materiais, prestadores de serviço, folha e órgãos de arrecadação.")
tabela("vendedores", vendedores, "Equipe comercial, região e percentual de comissão.")
tabela("funcionarios", funcionarios, "Quadro de pessoal com salários, ASO e treinamentos de NR-10, NR-12 e NR-35.")
tabela("produtos", produtos, "Catálogo: fábricas completas, equipamentos e peças de reposição, com custo padrão.")
tabela("materiais_estoque", estoque, "Materiais comprados, custo médio atual, estoque mínimo e saldo em 30/11/2026.")
tabela("lista_materiais", lista_materiais, "Estrutura de produto: materiais de cada equipamento e peça, equipamentos de cada fábrica.")
tabela("pedidos_venda", pedidos_venda, "Pedidos de venda com condição de pagamento, prazos e status.")
tabela("itens_pedido_venda", itens_pedido_venda, "Itens de cada pedido de venda.")
tabela("nf_saida", nf_saida, "Notas fiscais de venda emitidas.")
tabela("contas_receber", contas_receber, "Títulos a receber, com recebimentos, atrasos e inadimplência.")
tabela("cotacoes", cotacoes, "Cotações feitas com 2 ou 3 fornecedores antes de alguns pedidos de compra.")
tabela("pedidos_compra", pedidos_compra, "Pedidos de compra de materiais.")
tabela("itens_pedido_compra", itens_pedido_compra, "Itens de cada pedido de compra.")
tabela("nf_entrada", nf_entrada, "Cabeçalho das NF-e recebidas dos fornecedores (há um XML para cada uma).")
tabela("nf_entrada_itens", nf_entrada_itens, "Itens das NF-e recebidas, com o código e a descrição do fornecedor.")
tabela("de_para_fornecedor_material", [{"fornecedor_id": f, "codigo_produto_fornecedor": c, "material_codigo": m}
                                       for (f, m), c in sorted(cod_forn.items())],
       "Tradução do código do produto do fornecedor para o código interno do material.")
tabela("contas_pagar", contas_pagar, "Títulos a pagar: NF-e de entrada, despesas recorrentes, folha e tributos.")
tabela("extrato_bancario", extrato, "Extrato da conta corrente, com saldo dia a dia.")
tabela("leads_crm", leads, "Oportunidades comerciais do funil de vendas.")
tabela("licencas_certidoes", licencas_t, "Licenças, alvarás e certidões da empresa com validade.")
tabela("condicionantes", cond_t, "Condicionantes ambientais das licenças e seus prazos.")
tabela("residuos_mtr", mtr, "Manifestos de transporte de resíduos (MTR) emitidos.")


# --------------------------------------------------------------------------- #
# grava
# --------------------------------------------------------------------------- #
def fmt(v):
    if isinstance(v, dt.date):
        return v.isoformat()
    return v


def gravar():
    (OUT / "csv").mkdir(parents=True, exist_ok=True)
    (OUT / "xml_nfe_entrada").mkdir(exist_ok=True)
    for f in (OUT / "xml_nfe_entrada").glob("*.xml"):
        f.unlink()

    # CSV (UTF-8 com BOM, vírgula como separador, ponto decimal)
    for nome, linhas in TABELAS.items():
        cols = list(linhas[0].keys())
        with open(OUT / "csv" / f"{nome}.csv", "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.DictWriter(fh, fieldnames=cols)
            w.writeheader()
            for l in linhas:
                w.writerow({k: fmt(l.get(k)) for k in cols})

    # SQLite
    db = OUT / "metalurgica_modelo.sqlite"
    if db.exists():
        db.unlink()
    con = sqlite3.connect(db)
    for nome, linhas in TABELAS.items():
        cols = list(linhas[0].keys())
        tipos = {}
        for c in cols:
            v = next((l[c] for l in linhas if l.get(c) is not None), None)
            tipos[c] = "INTEGER" if isinstance(v, int) else "REAL" if isinstance(v, float) else "TEXT"
        con.execute(f"CREATE TABLE {nome} ({', '.join(f'{c} {tipos[c]}' for c in cols)})")
        con.executemany(f"INSERT INTO {nome} VALUES ({','.join('?' * len(cols))})",
                        [[fmt(l.get(c)) for c in cols] for l in linhas])
    con.commit()
    con.close()

    # Excel
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import get_column_letter
        wb = Workbook()
        wb.remove(wb.active)
        for nome, linhas in TABELAS.items():
            ws = wb.create_sheet(nome[:31])
            cols = list(linhas[0].keys())
            ws.append(cols)
            for l in linhas:
                ws.append([l.get(c) for c in cols])
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1F5130")
            for i, c in enumerate(cols, 1):
                larg = max(len(c), *(len(str(l.get(c) or "")) for l in linhas[:200]))
                ws.column_dimensions[get_column_letter(i)].width = min(45, larg + 2)
                if any(isinstance(l.get(c), dt.date) for l in linhas[:50]):
                    for row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                        row[0].number_format = "DD/MM/YYYY"
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
        wb.save(OUT / "metalurgica_modelo.xlsx")
    except ImportError:
        print("openpyxl não instalado: arquivo .xlsx não gerado")

    # XML das NF-e de entrada (layout simplificado da NF-e 4.00)
    dest_cnpj = so_digitos(EMPRESA["cnpj"])
    for nf, forn, det, aliq in xmls:
        itens_xml = "".join(
            f'<det nItem="{d["item"]}"><prod><cProd>{d["codigo_produto_fornecedor"]}</cProd>'
            f'<xProd>{escape(d["descricao"])}</xProd><NCM>{d["ncm"]}</NCM><CFOP>{d["cfop"]}</CFOP>'
            f'<uCom>{d["unidade"]}</uCom><qCom>{d["quantidade"]:.4f}</qCom>'
            f'<vUnCom>{d["valor_unitario"]:.10f}</vUnCom><vProd>{d["valor_total"]:.2f}</vProd></prod>'
            f'<imposto><ICMS><ICMS00><orig>0</orig><CST>00</CST><vBC>{d["valor_total"]:.2f}</vBC>'
            f'<pICMS>{aliq:.2f}</pICMS><vICMS>{d["valor_total"] * aliq / 100:.2f}</vICMS></ICMS00></ICMS>'
            f'</imposto></det>' for d in det)
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<nfeProc xmlns="http://www.portalfiscal.inf.br/nfe" versao="4.00"><NFe>'
            f'<infNFe Id="NFe{nf["chave_acesso"]}" versao="4.00">'
            f'<ide><cUF>{nf["chave_acesso"][:2]}</cUF><natOp>VENDA DE MERCADORIA</natOp><mod>55</mod>'
            f'<serie>{nf["serie"]}</serie><nNF>{nf["numero_nf"]}</nNF>'
            f'<dhEmi>{nf["data_emissao"].isoformat()}T{random.randint(8, 17):02d}:{random.randint(0, 59):02d}:00-03:00</dhEmi>'
            f'<tpNF>1</tpNF><xPed>{nf["numero_pedido_compra"]}</xPed></ide>'
            f'<emit><CNPJ>{so_digitos(forn["cnpj"])}</CNPJ><xNome>{escape(forn["razao_social"])}</xNome>'
            f'<enderEmit><xMun>{escape(forn["cidade"])}</xMun><UF>{forn["uf"]}</UF></enderEmit></emit>'
            f'<dest><CNPJ>{dest_cnpj}</CNPJ><xNome>{escape(EMPRESA["razao_social"])}</xNome>'
            f'<enderDest><xMun>Para de Minas</xMun><UF>MG</UF></enderDest></dest>'
            f'{itens_xml}'
            f'<total><ICMSTot><vBC>{nf["valor_produtos"]:.2f}</vBC><vICMS>{nf["valor_icms"]:.2f}</vICMS>'
            f'<vProd>{nf["valor_produtos"]:.2f}</vProd><vFrete>{nf["valor_frete"]:.2f}</vFrete>'
            f'<vIPI>{nf["valor_ipi"]:.2f}</vIPI><vNF>{nf["valor_total_nf"]:.2f}</vNF></ICMSTot></total>'
            f'<transp><modFrete>{"1" if nf["valor_frete"] else "0"}</modFrete></transp>'
            '</infNFe></NFe>'
            f'<protNFe versao="4.00"><infProt><chNFe>{nf["chave_acesso"]}</chNFe><cStat>100</cStat>'
            '<xMotivo>Autorizado o uso da NF-e</xMotivo></infProt></protNFe></nfeProc>')
        (OUT / nf["arquivo_xml"]).write_text(xml, encoding="utf-8")

    # OFX de novembro/2026 para o projeto de conciliação
    nov = [e for e in extrato[1:] if e["data"] >= dt.date(2026, 11, 1)]
    saldo_final = extrato[-1]["saldo"]
    trns = "".join(
        f"<STMTTRN><TRNTYPE>{'CREDIT' if e['valor'] > 0 else 'DEBIT'}</TRNTYPE>"
        f"<DTPOSTED>{e['data'].strftime('%Y%m%d')}</DTPOSTED><TRNAMT>{e['valor']:.2f}</TRNAMT>"
        f"<FITID>{e['data'].strftime('%Y%m%d')}{i:04d}</FITID><CHECKNUM>{escape(str(e['documento'] or ''))}</CHECKNUM>"
        f"<MEMO>{escape(e['historico'])}</MEMO></STMTTRN>\n" for i, e in enumerate(nov, 1))
    ofx = ("OFXHEADER:100\nDATA:OFXSGML\nVERSION:102\nSECURITY:NONE\nENCODING:USASCII\nCHARSET:1252\n"
           "COMPRESSION:NONE\nOLDFILEUID:NONE\nNEWFILEUID:NONE\n\n"
           "<OFX><BANKMSGSRSV1><STMTTRNRS><STMTRS><CURDEF>BRL</CURDEF>"
           "<BANKACCTFROM><BANKID>999</BANKID><BRANCHID>0001</BRANCHID><ACCTID>12345-6</ACCTID>"
           "<ACCTTYPE>CHECKING</ACCTTYPE></BANKACCTFROM>"
           "<BANKTRANLIST><DTSTART>20261101</DTSTART><DTEND>20261130</DTEND>\n"
           f"{trns}</BANKTRANLIST><LEDGERBAL><BALAMT>{saldo_final:.2f}</BALAMT><DTASOF>20261130</DTASOF>"
           "</LEDGERBAL></STMTRS></STMTTRNRS></BANKMSGSRSV1></OFX>\n")
    (OUT / "extrato_2026-11.ofx").write_text(ofx, encoding="cp1252")

    (OUT / "empresa.json").write_text(json.dumps(EMPRESA, ensure_ascii=False, indent=2), encoding="utf-8")


def resumo():
    fat_total = sum(n["valor_total_nf"] for n in nf_saida)
    venc = sum(c["valor"] for c in contas_receber if c["status"] == "Vencido")
    return {
        "pedidos de venda": len(pedidos_venda),
        "faturamento (NF de saída)": fat_total,
        "faturamento 2025": sum(n["valor_total_nf"] for n in nf_saida if n["data_emissao"].year == 2025),
        "faturamento jan–nov 2026": sum(n["valor_total_nf"] for n in nf_saida if n["data_emissao"].year == 2026),
        "títulos a receber vencidos (R$)": venc,
        "NF-e de entrada (XML)": len(nf_entrada),
        "títulos a pagar": len(contas_pagar),
        "lançamentos no extrato": len(extrato) - 1,
        "saldo bancário em 30/11/2026": extrato[-1]["saldo"],
        "menor saldo do período": minimo[0],
        "data do menor saldo": minimo[1].isoformat() if minimo[1] else None,
    }


if __name__ == "__main__":
    gravar()
    r = resumo()
    (OUT / "resumo.json").write_text(json.dumps(r, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    (OUT / "_armadilhas.json").write_text(json.dumps(ARMADILHAS, ensure_ascii=False, indent=2), encoding="utf-8")
    grupos = defaultdict(list)
    for a in ARMADILHAS:
        t, txt = a.split(": ", 1)
        grupos[t].append(txt)
    md = ["# Gabarito das armadilhas", "",
          "Problemas colocados de propósito na base. Cada projeto do portfólio deve encontrá-los sozinho;",
          "este arquivo serve para conferir se o projeto achou tudo. Não mostre para quem vai avaliar o projeto",
          "antes da demonstração.", "",
          "Além destes, a base tem problemas naturais: clientes inadimplentes, ASO e treinamentos de NR vencidos,",
          "certidões vencidas, condicionantes atrasadas, estoque abaixo do mínimo e cheque especial entre",
          "março e maio de 2026.", ""]
    for t, itens in grupos.items():
        md += [f"## {t}", ""] + [f"- {x}" for x in itens] + [""]
    (OUT.parent / "GABARITO_ARMADILHAS.md").write_text("\n".join(md), encoding="utf-8")
    (OUT / "_tabelas.json").write_text(json.dumps(
        {n: {"descricao": DESCRICOES[n], "linhas": len(l), "colunas": list(l[0].keys())}
         for n, l in TABELAS.items()}, ensure_ascii=False, indent=2), encoding="utf-8")
    for k, v in r.items():
        print(f"{k:32} {v:,.2f}" if isinstance(v, float) else f"{k:32} {v}")
    for n, l in TABELAS.items():
        print(f"  {n:30} {len(l):6} linhas")
    print(f"  armadilhas: {len(ARMADILHAS)}")
