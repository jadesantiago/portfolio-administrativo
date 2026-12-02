# Mapa comparativo de cotações

Monta o mapa de uma cotação de compra comparando as propostas pelo **custo de verdade**, e não pelo preço do papel. Testa todas as formas de dividir a compra entre os fornecedores e recomenda a mais barata que chega a tempo. Também revê o histórico de compras da empresa para mostrar onde se pagou a mais.

## O problema

O mapa de cotação costuma ser uma planilha com o preço de cada fornecedor lado a lado, e ganha o menor total. Assim ficam de fora três coisas que mudam a decisão:

- **Condição de pagamento.** Pagar R$ 100 em 30/60/90 dias custa menos que pagar R$ 100 em 28 dias, porque o dinheiro fica mais tempo no caixa. Numa empresa que paga juros de capital de giro, essa diferença é dinheiro de verdade.
- **Prazo de entrega.** A proposta mais barata não serve se o material chega depois do dia em que a fábrica precisa dele.
- **Dividir a compra.** Às vezes o melhor é comprar parte de um fornecedor e parte de outro. Com 3 fornecedores e 5 itens já são muitas combinações para testar à mão.

## A solução

```powershell
python mapa_cotacoes.py
```

Para uma cotação nova:

```powershell
python mapa_cotacoes.py --modelo
```

Esse comando cria `entrada/nova_cotacao.xlsx`, já preenchida com os materiais que estão abaixo do ponto de reposição no estoque. O comprador lança as propostas na aba Propostas e roda:

```powershell
python mapa_cotacoes.py --propostas entrada\nova_cotacao.xlsx
```

### Como o mapa decide

1. **Custo de cada proposta** = preço + IPI + frete.
2. **Custo efetivo:** cada parcela é trazida para hoje com 1,6% ao mês, a taxa do capital de giro da empresa. Pela regra, R$ 100 em 28/56 dias valem R$ 97,80 hoje, e R$ 100 em 30/60/90 dias valem R$ 96,88.
3. **Prazo:** a entrega prevista (hoje + prazo do fornecedor) é comparada com a data em que cada item é necessário.
4. **Cenários:** o script testa todas as combinações de fornecedores. Em cada uma, cada item vai para o mais barato da combinação, e o frete de cada fornecedor usado entra na conta. Ganha o cenário mais barato que entrega tudo no prazo. Se dividir a compra economiza menos de 0,5%, o mapa prefere um pedido só.
5. **Referência:** cada preço é comparado com o último preço pago pelo mesmo material.
6. **Alçada:** até R$ 10 mil aprova o comprador; até R$ 50 mil, o gerente administrativo; acima disso, a diretoria.

### O que sai

- **`saida/mapa_<solicitação>.xlsx`**: o mapa para aprovação. Traz a matriz de itens por fornecedor com o escolhido destacado, os totais, a condição, o custo efetivo, a entrega e as pendências. Também traz a recomendação por escrito, os campos de assinatura por alçada e uma aba com todos os cenários.
- **`saida/historico_compras.xlsx`**: as decisões passadas, as compras sem cotação acima do preço e os fornecedores.
- **`saida/painel.html`**: dashboard com três abas.
  - **Cotação aberta:** números da compra recomendada e a recomendação por escrito. Abaixo vêm quatro quadros:
    - o preço de cada fornecedor item a item, comparado ao último preço pago;
    - quanto cada alternativa de divisão custa a mais;
    - a entrega prevista contra a data em que a fábrica precisa;
    - o efeito da condição de pagamento.

    Por último, o mapa detalhado.
  - **Histórico de compras:** compras por mês com e sem cotação, mais as tabelas de alertas.
  - **Fornecedores:** pontualidade e vitórias em cotações.

## Resultado

### A cotação de exemplo (SC-2026-0047)

São 5 materiais de aço que estão abaixo do estoque mínimo na base, com três propostas fictícias. A planilha é criada por `gerar_exemplo.py`.

| Fornecedor | Total | Condição | Entrega | Observação |
|---|---|---|---|---|
| Aços Centro-Oeste | R$ 153.044 | 28/56 dias | 7 dias | Não cotou a chapa perfurada |
| Distribuidora Metal Forte | R$ 165.051 | 28 dias + frete | 14 dias | **Menor preço no papel**, mas 4 itens chegam depois do necessário |
| Siderúrgica Vale do Pará | R$ 169.301 | 30/60/90 dias | 10 dias | Cotou tudo |

**Recomendação:** dividir a compra entre Aços Centro-Oeste (3 itens) e Vale do Pará (2 itens), por R$ 167.119. Isso fica R$ 917 abaixo de comprar tudo da Vale do Pará.

A chapa de 4,75 mm vai para a Vale do Pará, mesmo custando mais no papel, porque o pagamento em 30/60/90 dias compensa a diferença de preço.

### O histórico da Metalúrgica Modelo

| | |
|---|---|
| Pedidos com cotação | 97 de 210 (46%). **R$ 6,9 milhões** foram comprados sem cotar |
| Compras sem cotação acima do preço da época | 65 itens pagos mais de 3% acima da mediana do mesmo material, **R$ 95,8 mil** a mais |
| Pago a mais por prazo | R$ 17,6 mil em 9 cotações, para ganhar em média 6 dias |
| Escolhas pelo menor preço que mudariam | 5, somando R$ 2,9 mil em valor presente |
| Fornecedor menos pontual | Distribuidora Metal Forte: 70% das entregas no prazo, contra 86% e 89% dos outros dois fornecedores de aço |

## Como sei que funciona

`testar_mapa.py` roda quatro grupos de testes:

1. **Valor presente:** as contas conferem com a fórmula feita à mão, e as alçadas funcionam nas bordas.
2. **Mapa do exemplo:** o total de cada proposta confere item a item. A recomendação é igual ao mínimo de uma **força bruta** feita no próprio teste, que experimenta cada item com cada fornecedor.
3. **Casos fabricados:**
   - uma proposta vencida fica fora de todos os cenários;
   - sem pressa de prazo, o fornecedor mais barato volta a ganhar;
   - um item que ninguém cotou impede a recomendação.
4. **Histórico:** contagens e valores conferem com consultas SQL independentes.

```powershell
python testar_mapa.py
```

## Tecnologias

Python 3 com `sqlite3`, `itertools` e openpyxl.

## Como levar para uma empresa de verdade

- **Propostas:** o comprador já recebe as propostas por e-mail ou PDF. Basta lançá-las na planilha modelo, ou usar a [leitura de propostas em PDF](../07-leitura-propostas-pdf/), que lança as propostas sozinha.
- **Taxa:** usar o custo real do dinheiro da empresa: a taxa do empréstimo de capital de giro, ou o rendimento da aplicação se a empresa tem caixa sobrando.
- **ICMS:** empresas que aproveitam crédito de ICMS devem descontá-lo do custo. Fornecedor de fora do estado tem alíquota diferente, e isso muda a comparação.
- **Regra da empresa:** exigir cotação acima de um valor. O histórico mostra quanto custa não cotar.
