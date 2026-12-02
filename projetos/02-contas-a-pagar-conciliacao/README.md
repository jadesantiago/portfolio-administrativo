# Contas a pagar com conciliação bancária

Casa cada lançamento do extrato do banco com o título certo do contas a pagar ou a receber. Depois aponta o que não fechou: dinheiro sem origem, boleto pago duas vezes, conta esquecida, crédito que ainda não compensou e tarifas que ninguém lançou.

## O problema

Conciliar o banco é conferir, linha a linha, se cada entrada e saída do extrato corresponde a um título baixado no sistema. Feito à mão, o trabalho é lento e cheio de pegadinhas:

- **O banco não escreve o que o sistema escreve.** O título diz "Manutenção Industrial MG Ltda. · NFS-e 5969", o extrato diz `PAG BOLETO MANUTENCAO INDUSTRIAL`: sem acento, cortado em 32 letras e sem número de documento.
- **Boleto recebido cai no dia seguinte.** Se o cliente pagou numa sexta, o crédito só aparece na segunda.
- **Valores repetem.** Vários títulos de R$ 649,90 ou de mesmo valor no mesmo mês.
- **Ninguém vê o que falta.** Um boleto pago duas vezes passa batido, porque as duas saídas têm título.

Com cerca de 1.270 lançamentos em 23 meses, a 1 minuto cada, são mais de **20 horas** só para casar as linhas. Os erros que mais custam são justamente os que escapam.

## A solução

```powershell
python conciliar.py
```

Para conciliar um extrato exportado do banco (OFX):

```powershell
python conciliar.py --ofx "C:\caminho\extrato.ofx"
```

### Como a conciliação decide

Para cada lançamento do extrato, o script procura títulos com o **mesmo valor** e dá uma nota a cada candidato:

| Critério | Peso |
|---|---|
| Nosso número do boleto aparece no histórico | decide sozinho |
| Data: pagamento sai no mesmo dia; boleto recebido cai em até 4 dias | perde pontos a cada dia de diferença |
| Nome: palavras do histórico batem com o nome do título, aceitando a última cortada pelo banco | até 40 pontos |
| Tipo de título: folha → `FOLHA SALARIOS`, ICMS → `DAE`, INSS e PIS/COFINS → `DARF`, FINAME → `BANCO REPASSADOR` | entra no nome |

Os pares são aceitos do mais provável para o menos provável, e cada título só pode ser usado uma vez. Assim, dois pagamentos iguais no mesmo mês não se confundem.

### O que não fecha vira pendência

| Pendência | O que fazer |
|---|---|
| **Pago em duplicidade**: mesmo documento do mesmo fornecedor pago duas vezes | Pedir estorno ou abater na próxima fatura |
| **Vencido sem pagamento**: título que ficou para trás | Pagar com juros ou negociar |
| **Lançamento sem título**: depósito sem origem, PIX sem identificação, estorno | Identificar com o banco ou com o cliente |
| **Crédito em trânsito**: boleto pago no último dia, que compensa no extrato seguinte | Conferir no próximo mês |
| **Encargo bancário**: tarifas, juros de cheque especial e IOF | Lançar como despesa bancária (sai um CSV pronto) |

Também confere se os **337 títulos liberados na conferência de NF-e** ([projeto 1](../01-conferencia-nfe/README.md)) já estão no contas a pagar, e monta a **agenda de pagamentos** semana a semana.

### O que sai

- **`saida/painel.html`**: painel visual com três abas, que abre em qualquer navegador:
  - **Pendências:** o que precisa de ação, com o que fazer em cada caso.
  - **Agenda de pagamentos:** gráfico por semana e lista.
  - **Extrato conciliado:** cada linha do banco com o título que casou, com filtro por mês, status e busca.
- **`saida/conciliacao_<data>.xlsx`**: as mesmas informações em planilha.
- **`saida/encargos_a_lancar.csv`**: tarifas, juros e IOF prontos para lançar.

## Resultado na base da Metalúrgica Modelo

| | |
|---|---|
| Lançamentos no extrato | 1.266 (jan/2025 a nov/2026) |
| Conciliados automaticamente | **1.206 (95,3%)**. O resto são encargos bancários, o empréstimo e as pendências |
| Pagos em duplicidade | 3 boletos, **R$ 17,5 mil** a recuperar |
| Vencidos sem pagamento | 3 títulos, R$ 37 mil, um deles com 500 dias de atraso |
| Lançamentos sem título | 5 (R$ 31 mil) |
| Encargos bancários não lançados | R$ 19,4 mil, incluindo os juros do cheque especial de março a maio/2026 |
| Tempo | menos de 0,1 segundo |

## Como sei que funciona

`testar_conciliacao.py` roda três testes:

1. **Gabarito.** As pendências encontradas são exatamente as colocadas de propósito na base:
   - 5 lançamentos sem título;
   - 3 duplicidades;
   - 1 crédito em trânsito;
   - 3 vencidos.

   Nenhum título a mais ou a menos.
2. **Vínculos certos.** A base guarda, escondido no extrato, o documento verdadeiro de cada pagamento. O script não usa essa informação; o teste usa, para conferir. Dos **1.070 vínculos conferidos, nenhum está errado**.
3. **OFX.** Rodando só com o arquivo OFX de novembro, o resultado é idêntico ao do extrato completo, e o saldo final bate.

```powershell
python testar_conciliacao.py
```

## Tecnologias

Python 3 com a biblioteca padrão (`sqlite3`, `re`, `unicodedata`) e openpyxl. O leitor de OFX foi feito sem bibliotecas externas.

## Como levar para uma empresa de verdade

- **Extrato:** quase todo banco exporta OFX pelo internet banking. Muitos também oferecem API de extrato, e o leitor é a única parte que muda.
- **Títulos:** saem do ERP por consulta ou planilha.
- **Rotina:** rodar toda manhã com o extrato do dia anterior. Assim a conciliação fica sempre em dia, em vez de virar um mutirão no fechamento do mês.
