# Conferência automática de NF-e de entrada

Lê os XML das notas fiscais recebidas dos fornecedores, confere cada nota com o cadastro e com o pedido de compra, e só libera para o contas a pagar o que está certo.

## O problema

Na indústria, toda nota de fornecedor precisa ser conferida antes de ser lançada e paga. É preciso checar:

- se a nota é válida e foi emitida para a empresa;
- se o fornecedor está cadastrado;
- se veio o que foi pedido, na quantidade pedida e pelo preço combinado.

Feito à mão, isso significa abrir o DANFE, procurar o pedido e comparar item por item. Com cerca de 4 minutos por nota, as 207 notas da base levariam umas **14 horas de trabalho**. Mesmo com esse tempo, o erro passa: um preço 4% acima numa nota de R$ 40 mil é fácil de não ver.

## A solução

Um script em Python que faz a conferência inteira **em menos de 1 segundo** e entrega uma planilha pronta para o comprador e para o financeiro.

```powershell
python conferir_nfe.py
```

Para conferir outra pasta de XML:

```powershell
python conferir_nfe.py --pasta "C:\caminho\dos\xml"
```

### O que é conferido em cada nota

| Verificação | Se falhar |
|---|---|
| Dígito verificador da chave de acesso e se CNPJ e número batem com a chave | Bloqueia |
| Protocolo de autorização da SEFAZ | Bloqueia |
| Nota já lida antes (mesma chave em outro arquivo) | Bloqueia |
| Destinatário é a empresa | Bloqueia |
| Fornecedor cadastrado | Bloqueia |
| Soma dos itens, IPI e frete fecham com o total | Bloqueia |
| Pedido de compra existe e é do mesmo fornecedor | Bloqueia |
| Código do produto do fornecedor tem material interno correspondente (de-para) | Bloqueia |
| Item cobrado que não estava no pedido | Bloqueia |
| Quantidade ou preço **acima** do pedido (tolerância de 0,5% no preço) | Bloqueia |
| Quantidade ou preço **abaixo** do pedido, ou item do pedido que não veio | Alerta: entrega parcial, manter saldo |

Cada nota termina como **Liberada**, **Liberada com alerta** ou **Bloqueada**.

### O que sai

- **`saida/conferencia_nfe_<data>.xlsx`**, com quatro abas:
  - **Resumo:** totais, valor bloqueado, quanto foi cobrado a mais e ocorrências por tipo.
  - **Divergências:** uma linha por problema, escrita para o comprador entender e cobrar o fornecedor.
  - **Notas:** uma linha por nota, com valores e status em cores.
  - **Itens:** cada item com código do fornecedor, material interno, quantidade e preço da nota e do pedido.
- **`saida/painel.html`**: o painel visual. Abre com dois cliques em qualquer navegador, sem instalar nada. Ele mostra:
  - os números da conferência;
  - a lista de notas com filtro por status e busca;
  - para cada nota, as ocorrências e a comparação item a item entre nota e pedido, com as diferenças destacadas.
- **`saida/titulos_a_lancar.csv`**: as parcelas das notas liberadas, com vencimento calculado pela condição de pagamento do fornecedor. Esse arquivo é a entrada do próximo projeto, o contas a pagar.

## Resultado na base da Metalúrgica Modelo

| | |
|---|---|
| Notas conferidas | 207 (R$ 13,3 milhões) |
| Liberadas | 178 |
| Liberadas com alerta (entrega parcial) | 15 |
| Bloqueadas | 14 (R$ 1,14 milhão segurado até acerto) |
| Cobrado a mais pelos fornecedores | **R$ 78,2 mil** em preço acima, quantidade a mais e itens não pedidos |
| Tempo | menos de 1 segundo, contra cerca de 14 horas no manual |

## Como sei que funciona

`testar_conferencia.py` roda três testes:

1. **Gabarito.** A base tem 29 notas com problemas colocados de propósito. O script pega as 29 e não barra nenhuma nota limpa.
2. **Contas a pagar.** As 337 parcelas geradas são iguais, centavo por centavo, às do contas a pagar da empresa.
3. **Arquivos com defeito.** São barrados:
   - a mesma nota salva duas vezes;
   - uma chave com um dígito trocado;
   - um preço alterado no XML.

   Um arquivo corrompido não derruba o processo: fica listado como ilegível.

```powershell
python testar_conferencia.py
```

Um detalhe que o teste pegou: o `round()` do Python arredonda meio centavo para o número par, o que deixava 24 parcelas com um centavo de diferença. O script usa arredondamento financeiro (meio centavo para cima).

## Tecnologias

Python 3, só com a biblioteca padrão mais o openpyxl:

- `xml.etree` para ler a NF-e;
- `sqlite3` para os pedidos, que fazem o papel do ERP;
- `openpyxl` para a planilha formatada.

Não depende de internet nem de sistema pago.

## Como levar para uma empresa de verdade

- **XML:** a pasta pode ser a caixa de e-mail de notas, exportada automaticamente, ou o download da SEFAZ.
- **Pedidos e cadastro:** saem do ERP por consulta SQL ou por exportação em planilha. Só a classe `Referencia` muda.
- **Agendamento:** o Agendador de Tarefas do Windows pode rodar o script todo dia de manhã e mandar a planilha por e-mail ao comprador.
