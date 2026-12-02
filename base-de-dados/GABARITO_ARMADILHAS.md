# Gabarito das armadilhas

Problemas colocados de propósito na base. Cada projeto do portfólio deve encontrá-los sozinho;
este arquivo serve para conferir se o projeto achou tudo. Não mostre para quem vai avaliar o projeto
antes da demonstração.

Além destes, a base tem problemas naturais: clientes inadimplentes, ASO e treinamentos de NR vencidos,
certidões vencidas, condicionantes atrasadas, estoque abaixo do mínimo e cheque especial entre
março e maio de 2026.

## clientes

- C0022 com CNPJ sem máscara (78923524000141).
- C0066 com razão social toda em maiúsculas.
- C0056 com CNPJ sem máscara (34479672000143).
- C0025 com CNPJ sem máscara (42476134000123).
- C0018 com CNPJ sem máscara (70567090000182).
- C0065 com CNPJ sem máscara (52845618000156).
- C0085 é cadastro duplicado de C0044 (mesmo CNPJ, nome escrito diferente).

## contas_receber

- CR000494 pago em 2026-11-30 por boleto, crédito só cai em 2026-12-01 (fora do extrato).

## nf_entrada

- NF 75459 (Siderúrgica Vale do Pará Ltda.) diverge do pedido PC-25-0001: quantidade faturada diferente da pedida.
- NF 6069 (Aços Centro-Oeste Ltda.) diverge do pedido PC-25-0041: quantidade faturada diferente da pedida.
- NF 25576 (Parafusos Itaúna Ltda.) diverge do pedido PC-25-0054: preço unitário acima do pedido.
- NF 25584 (Parafusos Itaúna Ltda.) diverge do pedido PC-25-0064: preço unitário acima do pedido.
- NF 44596 (Distribuidora Metal Forte Ltda.) diverge do pedido PC-25-0067: preço unitário acima do pedido.
- NF 72644 (Elétrica Contato Distribuidora Ltda.) diverge do pedido PC-25-0071: preço unitário acima do pedido.
- NF 44649 (Distribuidora Metal Forte Ltda.) diverge do pedido PC-25-0073: item cobrado que não estava no pedido.
- NF 6185 (Aços Centro-Oeste Ltda.) diverge do pedido PC-25-0087: item cobrado que não estava no pedido.
- NF 20030 (Eletromotores Minas Ltda.) diverge do pedido PC-25-0097: preço unitário acima do pedido.
- NF 25739 (Parafusos Itaúna Ltda.) diverge do pedido PC-26-0003: item cobrado que não estava no pedido.
- NF 6317 (Aços Centro-Oeste Ltda.) diverge do pedido PC-26-0025: quantidade faturada diferente da pedida.
- NF 44832 (Rolamentos Central Ltda.) diverge do pedido PC-26-0037: quantidade faturada diferente da pedida.
- NF 76255 (Siderúrgica Vale do Pará Ltda.) diverge do pedido PC-26-0038: item cobrado que não estava no pedido.
- NF 58318 (Solda Fácil Comércio Ltda.) diverge do pedido PC-26-0051: item cobrado que não estava no pedido.
- NF 76520 (Siderúrgica Vale do Pará Ltda.) diverge do pedido PC-26-0082: preço unitário acima do pedido.
- NF 76579 (Siderúrgica Vale do Pará Ltda.) diverge do pedido PC-26-0084: quantidade faturada diferente da pedida.
- NF 45158 (Distribuidora Metal Forte Ltda.) diverge do pedido PC-26-0085: quantidade faturada diferente da pedida.

## pedidos_compra

- PC-25-0057 recebido parcialmente (NF 44514), saldo ainda pendente.
- PC-25-0061 recebido parcialmente (NF 50196), saldo ainda pendente.
- PC-25-0068 recebido parcialmente (NF 75901), saldo ainda pendente.
- PC-25-0094 recebido parcialmente (NF 44806), saldo ainda pendente.
- PC-25-0100 recebido parcialmente (NF 75987), saldo ainda pendente.
- PC-26-0007 recebido parcialmente (NF 20088), saldo ainda pendente.
- PC-26-0017 recebido parcialmente (NF 22806), saldo ainda pendente.
- PC-26-0040 recebido parcialmente (NF 6531), saldo ainda pendente.
- PC-26-0058 recebido parcialmente (NF 76350), saldo ainda pendente.
- PC-26-0063 recebido parcialmente (NF 6664), saldo ainda pendente.
- PC-26-0071 recebido parcialmente (NF 72789), saldo ainda pendente.
- PC-26-0089 recebido parcialmente (NF 6792), saldo ainda pendente.

## contas_pagar

- CP000222 é o mesmo documento de CP000216 (NFS-e 2705, R$ 6899.59) pago duas vezes.
- CP000377 é o mesmo documento de CP000374 (Fatura frota 12/2025, R$ 8531.97) pago duas vezes.
- CP000617 é o mesmo documento de CP000616 (NFS-e 5969, R$ 2065.63) pago duas vezes.

## extrato

- lançamento sem título correspondente em 2025-06-17 – DEPOSITO NAO IDENTIFICADO – R$ 4780.00.
- lançamento sem título correspondente em 2026-03-09 – PIX REC NAO IDENTIFICADO – R$ 12350.00.
- lançamento sem título correspondente em 2026-08-21 – PIX ENV REEMBOLSO DESPESAS – R$ -1863.40.
- lançamento sem título correspondente em 2026-10-14 – ESTORNO PAG BOLETO – R$ 2954.12.
- lançamento sem título correspondente em 2026-11-24 – DEPOSITO NAO IDENTIFICADO – R$ 9100.00.
