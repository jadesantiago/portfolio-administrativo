# Relatório de análise comercial para a diretoria

Um relatório mensal que **se escreve sozinho**. O script lê vendas, notas, pedidos, clientes e CRM, calcula os indicadores e escreve o texto para a diretoria, com gráficos, tabelas e recomendações. As frases mudam conforme os números: crescimento ou queda, concentração alta ou baixa, prazo bom ou ruim.

## O problema

Todo mês alguém do administrativo monta o relatório comercial:

1. exporta planilhas do sistema;
2. cruza vendas com CRM e cadastro;
3. faz gráficos;
4. escreve o texto.

Leva um ou dois dias, e o texto costuma descrever números ("vendemos X") em vez de explicar o que eles significam e o que fazer.

## A solução

```powershell
python gerar_relatorio.py
```

Para outro mês:

```powershell
python gerar_relatorio.py --mes 2026-06
```

O relatório sai em três formatos, na pasta `saida/`:

- **PDF** (`relatorio_comercial_<mês>.pdf`): A4, fundo branco, fonte sem serifa e logo da empresa no cabeçalho. É o arquivo para anexar no e-mail da diretoria ou imprimir. O próprio script gera o PDF com o Edge ou o Chrome instalado no computador, sem biblioteca extra.
- **HTML**: o mesmo conteúdo para ler no navegador ou mandar por link.
- **Excel**: as tabelas por trás de cada número.

A logo fica em `base-de-dados/logo_metalurgica_modelo.svg`. Para usar a logo de outra empresa, basta trocar esse arquivo.

### O que o relatório analisa

| Seção | Conteúdo |
|---|---|
| Resumo | Os 4 ou 5 fatos que a diretoria precisa saber, em linguagem direta |
| Faturamento | Acumulado no ano contra o mesmo período do ano anterior, mês a mês, por linha de produto, margem bruta estimada |
| Prazo e carteira | % de pedidos entregues no prazo prometido, atraso médio, carteira a faturar e quando entra, cancelamentos |
| Vendedores | Faturamento, crescimento, ticket médio, desconto concedido e conversão no CRM |
| Clientes e regiões | Concentração nos maiores clientes, clientes novos, faturamento por estado, clientes parados há 12 meses |
| Pós-venda | Clientes com máquinas nossas que nunca compraram peças de reposição |
| Funil | Conversão por origem da oportunidade, motivos de perda, propostas ativas e oportunidades esquecidas |
| Recomendações | Só as que os números justificam. Cada uma traz o número que a sustenta |

### O texto é calculado, não copiado

Cada frase é montada por regras a partir dos dados. Alguns exemplos:

- **Prazo:** se menos de 80% dos pedidos saem no prazo, o relatório diz isso no resumo. Se "prazo de entrega" for também o principal motivo de perda no CRM, ele liga os dois fatos e recomenda atacar o prazo antes de buscar mais vendas.
- **Concentração:** se os 10 maiores clientes passam de 50% da receita, entra um alerta de concentração.
- **Funil:** oportunidades "abertas" sem contato há mais de 90 dias são separadas das ativas. Elas inflam a previsão de vendas, e o relatório recomenda limpá-las.
- **Crescimento enganoso:** quando um vendedor tinha base mínima no ano anterior, a variação aparece como "base pequena" em vez de um "+2.900%" sem sentido.

## O que o relatório de novembro/2026 encontrou

| | |
|---|---|
| Faturamento jan–nov | **R$ 14,6 milhões**, +44% sobre 2025, puxado por fábricas completas |
| Pedidos no prazo | **60%**. Fábricas completas: 56% |
| Concentração | 10 maiores clientes = **67%** da receita |
| Carteira a faturar | R$ 4,4 milhões em 17 pedidos |
| Funil | R$ 7,0 milhões em propostas ativas. Outras 36 oportunidades (R$ 25,4 milhões) estão "abertas" sem contato há mais de 90 dias |
| Pós-venda | 5 clientes com máquinas nossas nunca compraram peças. 8 clientes não compram há mais de 12 meses |

O relatório fecha com 6 recomendações:

- prazo de entrega;
- programa de peças para a base instalada;
- concentração nos maiores clientes;
- canal de melhor conversão;
- política de desconto;
- limpeza do CRM.

## Como sei que os números estão certos

`testar_relatorio.py` roda quatro testes:

1. **Consulta independente.** Faturamento, carteira e cancelamentos conferem com consultas SQL feitas separadamente no teste.
2. **Cortes fecham.** A soma por linha, por vendedor, por estado e por mês é igual ao total, e as participações somam 100%.
3. **Texto fiel.** Cada número citado no texto é o número calculado, e nenhum valor sai vazio.
4. **Todos os meses.** O relatório é gerado sem erro para os 23 meses da base, de jan/2025 a nov/2026.

```powershell
python testar_relatorio.py
```

## Detalhes de construção

- Gráficos em SVG gerados pelo próprio Python, sem biblioteca de gráficos. Cada barra mostra o valor ao passar o mouse, e o gráfico mensal tem a tabela com os números logo abaixo.
- As cores dos gráficos foram validadas para daltonismo e contraste.
- No PDF, as tabelas de apoio aparecem abertas e nenhum bloco (gráfico, tabela pequena, recomendação) é cortado na virada de página.
- Python 3 com `sqlite3` e openpyxl. Nada de internet nem serviço pago.

## Como levar para uma empresa de verdade

- **Dados:** trocar as consultas da função `analisar()` pelas do ERP e do CRM da empresa.
- **Agendamento:** agendar para o primeiro dia útil do mês e enviar o link à diretoria.
- **Regras de texto:** as regras ficam em `escrever()` e são fáceis de ajustar ao que a diretoria quer acompanhar.
