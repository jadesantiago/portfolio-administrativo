#!/usr/bin/env python3
"""
Cria a planilha de exemplo entrada/SC-2026-0047.xlsx: uma solicitação de compra de aço
para os materiais abaixo do ponto de reposição (dados reais da base) e três propostas
fictícias, montadas para mostrar os casos que o mapa precisa tratar:

    F001  preço baixo, 28/56 dias, entrega em 7 dias, mas não cota a chapa perfurada
    F002  preço um pouco maior, 30/60/90 dias (paga mais tarde), entrega em 10 dias, cota tudo
    F003  menor preço no papel, mas cobra frete e entrega em 14 dias, depois do que a fábrica precisa
"""
import datetime as dt
import math

from openpyxl import load_workbook

import mapa_cotacoes as mc

HOJE = dt.date.fromisoformat(mc.HOJE_PADRAO)
FATORES = {  # preço unitário = custo médio x fator; None = não cotou
    "F001": {"M002": 0.990, "M005": 0.990, "M006": 0.980, "M007": 1.000, "M031": None},
    "F002": {"M002": 0.995, "M005": 1.000, "M006": 1.000, "M007": 1.020, "M031": 1.010},
    "F003": {"M002": 0.975, "M005": 0.975, "M006": 0.970, "M007": 0.950, "M031": 0.990},
}
CONDICOES = {"F001": ("28/56 dias", 7, 0.0), "F002": ("30/60/90 dias", 10, 0.0), "F003": ("28 dias", 14, 1850.0)}


def main():
    con = mc.abrir_base()
    destino = mc.gerar_modelo(mc.EXEMPLO, con, HOJE)
    mats = mc.materiais(con)
    wb = load_workbook(destino)
    ws = wb["Solicitação"]
    ws["B1"] = "SC-2026-0047"
    ws["B3"] = "PCP · Analista de PCP"
    # o exemplo é a cotação de aço: tira as linhas de outras categorias
    for linha in range(ws.max_row, 5, -1):
        cod = ws.cell(linha, 1).value
        if cod and mats[cod]["categoria"] != "Aço":
            ws.delete_rows(linha)
    codigos = [ws.cell(i, 1).value for i in range(6, ws.max_row + 1) if ws.cell(i, 1).value]
    assert sorted(codigos) == sorted(FATORES["F002"]), codigos
    wp = wb["Propostas"]
    for fid, fatores in FATORES.items():
        cond, prazo, frete = CONDICOES[fid]
        for cod in codigos:
            if fatores[cod] is None:
                continue
            preco = math.floor(mats[cod]["custo_medio"] * fatores[cod] * 100) / 100
            wp.append([fid, cod, preco, 0, frete, prazo, cond, HOJE + dt.timedelta(days=10)])
    wb.save(destino)
    print("Exemplo:", destino)


if __name__ == "__main__":
    main()
