# Metalúrgica Modelo Ltda. – base de dados fictícia

Base de dados de uma empresa **inventada**, usada como fonte única para todos os projetos do meu portfólio de automação administrativa. Os projetos se conectam: a NF-e extraída alimenta o contas a pagar, que alimenta a previsão de caixa, que entra no relatório da diretoria.

Nomes, CNPJs, CPFs e valores foram gerados por script. CNPJs e CPFs têm dígitos verificadores válidos para servirem em validações, mas são números aleatórios e não identificam ninguém.

## A empresa

| | |
|---|---|
| Ramo | Projeto, fabricação e montagem de equipamentos e fábricas de ração animal |
| Sede | Pará de Minas – MG |
| Regime | Lucro Presumido |
| Pessoas | 53 funcionários ativos (produção, engenharia, montagem externa, comercial e administrativo) |
| Mercado | MG, GO, MT, MS, SP, PR, BA, ES, Paraguai e Bolívia |
| Faturamento | cerca de R$ 12,6 milhões em 2025 e R$ 14,6 milhões de janeiro a novembro de 2026 |
| Período | pedidos desde julho/2024; financeiro e extrato de 01/01/2025 a 30/11/2026 |

Situações da empresa que os projetos podem explorar:

- **Fábricas completas** são poucas, caras e demoram de 3 a 5 meses: o caixa depende do calendário de entradas, FINAME e saldos na entrega.
- **Cheque especial** entre março e maio de 2026, com juros no extrato.
- **Empréstimo** de capital de giro de R$ 1,5 milhão (março/2025, 24 parcelas).
- **Cerca de R$ 1 milhão em títulos vencidos**, concentrados em poucos clientes com histórico de atraso.
- **Reajuste de 6%** na tabela de preços em janeiro/2026.
- **Aço sobe cerca de 7% ao ano** e os outros insumos cerca de 4%.

## Arquivos

| Arquivo | Para que serve |
|---|---|
| `dados/metalurgica_modelo.xlsx` | Todas as tabelas, uma aba cada, para abrir no Excel |
| `dados/metalurgica_modelo.sqlite` | As mesmas tabelas em banco SQLite, para SQL, Python e Power BI |
| `dados/csv/*.csv` | Uma tabela por arquivo (UTF-8, vírgula como separador, ponto decimal) |
| `dados/xml_nfe_entrada/*.xml` | Um XML por NF-e recebida, no layout da NF-e 4.00 (simplificado) |
| `dados/extrato_2026-11.ofx` | Extrato de novembro/2026 no formato OFX, como os bancos exportam |
| `dados/empresa.json` | Dados cadastrais da empresa |
| `dados/resumo.json` | Totais da base, para conferência |
| `GABARITO_ARMADILHAS.md` | Lista dos problemas colocados de propósito |
| `gerar_base.py` | Script que gera tudo |

Para gerar de novo (sai sempre igual, porque a semente é fixa):

```powershell
python gerar_base.py
```

## Tabelas

**Cadastros**

| Tabela | Conteúdo |
|---|---|
| `clientes` | 85 clientes: segmento, porte, cidade, vendedor e limite de crédito |
| `fornecedores` | Materiais, serviços, banco, sócios, folha e órgãos de arrecadação |
| `vendedores` | 4 vendedores, região e % de comissão |
| `funcionarios` | 60 pessoas (7 desligadas): salário, ASO e treinamentos de NR-10, NR-12 e NR-35 |
| `produtos` | 5 fábricas, 16 equipamentos e 12 peças, com preço, custo padrão e margem |
| `materiais_estoque` | 32 materiais: custo médio, estoque mínimo, saldo e consumo mensal |
| `lista_materiais` | Materiais de cada equipamento e peça, e equipamentos de cada fábrica |

**Vendas**

| Tabela | Conteúdo |
|---|---|
| `leads_crm` | 320 oportunidades: origem, etapa, valor estimado e motivo de perda |
| `pedidos_venda` / `itens_pedido_venda` | Pedidos com condição de pagamento, prazo prometido, faturamento e status |
| `nf_saida` | Notas de venda com CFOP e ICMS |
| `contas_receber` | Parcelas, recebimentos, juros, atrasos e inadimplência |

**Compras**

| Tabela | Conteúdo |
|---|---|
| `cotacoes` | Cotações com 2 ou 3 fornecedores e o motivo da escolha |
| `pedidos_compra` / `itens_pedido_compra` | Pedidos de compra de materiais |
| `nf_entrada` / `nf_entrada_itens` | NF-e recebidas (as mesmas dos XML) |
| `de_para_fornecedor_material` | Código do fornecedor → código interno do material |

**Financeiro**

| Tabela | Conteúdo |
|---|---|
| `contas_pagar` | NF-e, despesas fixas, folha, tributos, empréstimo e lucros |
| `extrato_bancario` | Conta corrente com saldo após cada lançamento |

**Meio ambiente e documentos**

| Tabela | Conteúdo |
|---|---|
| `licencas_certidoes` | Licença ambiental, AVCB, alvará, outorga e certidões, com validade |
| `condicionantes` | Condicionantes das licenças com periodicidade e próximo prazo |
| `residuos_mtr` | Manifestos de transporte de resíduos com classe, destinação e CDF |

Datas estão no formato `AAAA-MM-DD`. Valores estão em reais. O "hoje" da base é **02/12/2026**, usado para calcular o que está vencido.

## Como as tabelas se ligam

```mermaid
erDiagram
    clientes ||--o{ pedidos_venda : faz
    vendedores ||--o{ clientes : atende
    pedidos_venda ||--|{ itens_pedido_venda : tem
    produtos ||--o{ itens_pedido_venda : vendido
    pedidos_venda ||--o| nf_saida : fatura
    pedidos_venda ||--o{ contas_receber : gera
    produtos ||--o{ lista_materiais : composto
    fornecedores ||--o{ pedidos_compra : recebe
    pedidos_compra ||--|{ itens_pedido_compra : tem
    pedidos_compra ||--o{ cotacoes : cotado
    pedidos_compra ||--o| nf_entrada : entregue
    nf_entrada ||--|{ nf_entrada_itens : tem
    nf_entrada ||--o{ contas_pagar : gera
    fornecedores ||--o{ contas_pagar : cobra
    licencas_certidoes ||--o{ condicionantes : exige
```

Chaves de ligação:

- `contas_receber.nosso_numero` aparece no histórico do extrato (`LIQ COBRANCA 5000…`).
- `contas_pagar.documento` traz o número da NF.
- `nf_entrada.numero_pedido_compra` também está no XML, na tag `<xPed>`.

## Projetos que usam esta base

| Projeto | Tabelas principais |
|---|---|
| Extração de dados de NF-e e conferência com o pedido | XML, `pedidos_compra`, `de_para_fornecedor_material` |
| Contas a pagar com conciliação bancária | `contas_pagar`, `extrato_bancario`, OFX |
| Central de cobrança e crédito com previsão de caixa | `contas_receber`, `clientes`, `pedidos_venda`, `contas_pagar` |
| Relatório de análise comercial para a diretoria | `pedidos_venda`, `itens_pedido_venda`, `leads_crm`, `produtos` |
| Gerador de propostas | `produtos`, `lista_materiais`, `clientes` |
| Comparativo de cotações e reposição de estoque | `cotacoes`, `materiais_estoque`, `lista_materiais` |
| Vencimentos de ASO e NR | `funcionarios` |
| Gestão de licenças, condicionantes e resíduos | `licencas_certidoes`, `condicionantes`, `residuos_mtr` |
