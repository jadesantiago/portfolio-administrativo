# Previsão de compras pela estrutura do produto (MRP simples)

Parte da carteira de pedidos de venda, abre cada fábrica e cada equipamento em materiais e calcula o que comprar, quanto e em que dia fazer o pedido. Assim o material chega antes de a fabricação começar. O painel traz um desenho 3D de cada equipamento, feito com Three.js, e pinta cada peça conforme a situação de compra do material dela.

## O problema

Numa metalúrgica que fabrica equipamentos sob encomenda, o comprador normalmente só descobre a falta de material quando a produção pede. Aí já é tarde: a chapa leva duas semanas para chegar, e o equipamento atrasa.

Os dados para prever essa falta já existem, mas estão espalhados:

- a **carteira** mostra o que foi vendido e quando entrega;
- a **estrutura do produto** mostra que uma fábrica de ração tem 4 silos, 2 misturadores, 3 roscas…, e que cada misturador leva tanto de chapa, tantos motores e tantos rolamentos;
- o **estoque** mostra o que já tem e o mínimo de segurança;
- os **pedidos de compra** mostram o que já está a caminho;
- o **histórico de notas** mostra quanto tempo cada fornecedor demora de verdade.

Fazer essa conta à mão para 17 pedidos, 175 equipamentos e 27 materiais, semana a semana, não é viável. O MRP faz essa conta.

## A solução

```powershell
python mrp.py
```

```powershell
python mrp.py --hoje 2027-01-04
```

### Como a conta é feita

1. **Explosão:** cada pedido da carteira (em produção ou aguardando crédito) é aberto em até três níveis:
   ```
   fábrica completa  →  equipamentos  →  materiais
   ```
2. **Data em que o material precisa estar no almoxarifado:**
   - equipamento vendido sozinho: entrega − prazo de fabricação;
   - equipamento de uma fábrica: entrega − 15 dias de montagem − prazo de fabricação do equipamento.

   Pedido em produção cuja fabricação já começou já tirou o material do estoque, por isso sai da conta.
3. **Registro semana a semana**, para cada material:
   ```
   estoque projetado = estoque atual + compras a receber − necessidades
   ```
   Quando o projetado fura o estoque mínimo, o MRP gera uma **compra planejada**:
   - **quantidade:** cobre as 4 semanas seguintes, uma compra por mês em vez de uma por semana, arredondada ao lote (50 kg de aço, 5 m de cabo, 18 L de tinta);
   - **fornecedor:** o que mais vendeu aquele material para a empresa;
   - **data de pedir:** data de precisar − prazo real do fornecedor, medido no histórico (pedido até a entrada da nota), + 2 dias de folga.
4. **Situação de cada compra:** *pedir hoje (já atrasado)*, *pedir esta semana* ou *programado*.

### O que sai

- **`saida/plano_compras_<data>.xlsx`**, com quatro abas:
  - resumo;
  - plano de compras, com a cor de cada situação;
  - registro MRP de cada material semana a semana;
  - necessidades por pedido, que mostram de onde veio cada quilo.
- **`saida/solicitacao_cotacao.xlsx`**: os materiais a pedir nos próximos 30 dias, no formato do [mapa de cotações](../05-mapa-cotacoes/). O comprador lança as propostas e roda o mapa.
- **`saida/painel.html`**: o dashboard.
  - **Desenho 3D** de cada equipamento, peça de reposição e fábrica completa. Gira com o mouse e mostra o nome e o material de cada peça ao passar o mouse.
    - **Cores reais:** a chapa verde é a tinta da empresa, o cinza é o aço, o azul são os motores.
    - **Situação do material:** cada peça fica vermelha, amarela ou verde, conforme a compra do material dela.
  - **Estrutura do produto:** ao passar o mouse num equipamento da lista, ele acende no desenho da fábrica.
  - **Compras por semana:** quanto comprar por semana, por situação.
  - **Plano de compras com filtros.** Ao clicar num material, aparecem o estoque projetado dele e o registro MRP.
  - **Fabricação da carteira:** cronograma dos pedidos, com a linha de hoje.

## Resultado na Metalúrgica Modelo (02/12/2026)

| | |
|---|---|
| Carteira | 17 pedidos, 3 deles fábricas completas, **175 equipamentos** a fabricar |
| Materiais usados | 27, dos quais 23 precisam de compra |
| Compras planejadas | **59**, somando **R$ 827,6 mil** até março |
| Pedir hoje, já atrasadas | **15**. A mais antiga devia ter sido pedida há 21 dias |
| Pedir esta semana | 6, entre elas **16,3 t de chapa de 3 mm** (R$ 146 mil) |
| A pedir em 30 dias | R$ 608 mil, 22 materiais enviados para cotação |

O caso mais urgente é a fábrica de alta performance (PV-26-0134). Cabo, cantoneira, perfil U, tubo e motores deviam ter sido pedidos em novembro para os equipamentos dela ficarem prontos 15 dias antes da entrega. Sem o MRP, esse atraso só aparece quando a produção vai buscar o material.

## Como sei que funciona

`testar_mrp.py` roda cinco grupos de testes:

1. **Explosão:** o total de cada material confere com uma consulta SQL independente, que multiplica pedido × estrutura da fábrica × estrutura do equipamento.
2. **Datas:**
   - o início da fabricação segue a regra de montagem;
   - só saem da conta necessidades de pedidos em produção com data já passada.
3. **Plano:**
   - com as compras planejadas, o estoque projetado nunca fica abaixo do mínimo;
   - toda quantidade é múltipla do lote;
   - data de pedir = data de precisar − prazo;
   - o registro fecha semana a semana.
4. **Caso fabricado:** um material com contas feitas à mão.
5. **Integração:** o mapa de cotações (projeto 5) lê a solicitação gerada.

```powershell
python testar_mrp.py
```

## Tecnologias

- **Python 3:** `sqlite3` e openpyxl.
- **Painel:** HTML e SVG, e o 3D em Three.js (r128).
- **Modelos 3D:** em `modelos3d.js`, montados com formas simples (caixas, cilindros, cones) a partir das medidas típicas de cada equipamento. Não usam nenhum arquivo externo.

O desenho 3D carrega a biblioteca Three.js da internet. Sem conexão, o resto do painel funciona normalmente, e o palco 3D mostra um aviso no lugar do desenho.

## Como levar para uma empresa de verdade

- **Estrutura do produto:** é o cadastro mais importante. Se a lista de materiais estiver errada, o MRP compra errado. Vale começar pelos 5 equipamentos mais vendidos.
- **Estoque:** o MRP só é tão bom quanto o saldo do estoque. Inventário rotativo e baixa de requisição no dia.
- **ERP:** a conta é a mesma do módulo MRP de ERPs como TOTVS e SAP. Este projeto mostra a lógica e serve para empresas que ainda não usam o módulo, ou para conferir o resultado do ERP.
- **Lote e cobertura:** ajustar por material. Parafuso compra-se por caixa e para 3 meses; chapa, para 4 semanas.
