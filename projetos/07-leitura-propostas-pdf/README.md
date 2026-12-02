# Leitura de propostas de fornecedores em PDF

O programa lê as propostas que os fornecedores mandam em PDF, cada uma num layout, e tira delas o fornecedor, as condições e os preços. Converte as unidades, confere as contas e lança tudo na planilha do [mapa de cotações](../05-mapa-cotacoes/). O comprador não digita nada e só confere o que o programa marcou.

## O problema

Para montar um mapa de cotações, o comprador abre cada PDF e redigita preço, condição de pagamento, prazo, frete e validade de cada item numa planilha. Esse trabalho tem três riscos:

- **Cada fornecedor escreve de um jeito.** Um usa o nosso código do material, outro escreve "CHAPA LAMINADA A QUENTE ASTM A36 4,75MM". Um cobra por kg, outro por tonelada, outro por barra de 6 m. "28 DDL", "28 e 56 dias" e "30/60/90 DDL" querem dizer coisas parecidas, escritas de formas diferentes.
- **Erro de digitação, do fornecedor ou nosso.** Um total de linha impresso errado passa batido, e um preço redigitado com um dígito trocado muda a decisão.
- **Tempo:** três propostas de cinco itens já são mais de cem valores para redigitar e conferir.

## A solução

```powershell
python ler_propostas_pdf.py
```

Para outra solicitação, com os PDFs numa pasta:

```powershell
python ler_propostas_pdf.py --pasta "C:\Compras\SC-2026-0051" --solicitacao "C:\Compras\SC-2026-0051.xlsx"
```

Os PDFs de exemplo são criados por `gerar_exemplo.py`:

```powershell
python gerar_exemplo.py
```

### Como o programa lê um PDF

O programa não tem um molde por fornecedor. Ele lê qualquer layout do mesmo jeito:

1. **Texto com posição:** tira do PDF cada pedaço de texto com o lugar dele na página (biblioteca pypdf) e junta os pedaços em linhas.
2. **Fornecedor:** procura os CNPJs, confere o dígito verificador, descarta o CNPJ da própria empresa (que aparece como cliente) e acha o fornecedor no cadastro.
3. **Campos pelos rótulos de costume:**
   - **Número:** "Nº", "Orçamento", "Cotação".
   - **Data:** em número ou por extenso.
   - **Validade:** uma data, ou "10 dias" contados da emissão.
   - **Pagamento:** "28 e 56 dias" e "28/56 DDL" viram "28/56 dias".
   - **Entrega:** "dias úteis" são convertidos em dias corridos.
   - **Frete:** CIF = 0; FOB = o valor escrito.
   - **IPI** e **total**.
4. **Tabela:** acha o cabeçalho da tabela pelos nomes das colunas (descrição, quantidade, unidade, unitário, total). Cada valor vai para a coluna em que está escrito, mesmo quando a tabela continua na página seguinte.
5. **Material:** liga cada item a um material da solicitação.
   - Pelo nosso código, quando o fornecedor o escreve.
   - Senão, pela descrição mais parecida, com números (bitola, espessura) pesando o dobro.
   - A unidade precisa ser compatível.
6. **Unidade:** a tonelada vira kg e a barra de 6 m vira metro. O preço vai para a unidade da solicitação.
7. **Conferência:**
   - quantidade × preço = total da linha;
   - soma dos itens = total da proposta;
   - quantidade cotada = quantidade pedida;
   - validade;
   - item não cotado.

### O que sai

- **`saida/<solicitação>_propostas.xlsx`**: a planilha no formato do mapa de cotações, já preenchida, com quatro abas:
  - **Solicitação:** os materiais pedidos.
  - **Propostas:** as linhas lidas, prontas para rodar `mapa_cotacoes.py --propostas`.
  - **Origem:** de que arquivo e de que texto veio cada número.
  - **Conferência:** o que o comprador precisa olhar.
- **`saida/painel.html`**: o dashboard de conferência.
  - A página de cada PDF é redesenhada com o texto que o programa tirou dele.
  - Cada valor lido fica marcado com uma caixa. Ao passar o mouse num campo ou num item, a caixa correspondente acende na página.
  - Ao lado ficam o valor normalizado, o texto original e o que conferir.
  - No fim aparecem as linhas lançadas e o resultado do mapa.

## Resultado na cotação SC-2026-0047

São quatro PDFs, como chegaram por e-mail:

| Arquivo | Fornecedor | O que o leitor fez |
|---|---|---|
| `Proposta 4471-2026 Acos Centro-Oeste.pdf` | Aços Centro-Oeste | Ligou os itens pelo nosso código. Viu que a chapa perfurada não foi cotada ("não fornecemos este item") |
| `ORC-26-1187.pdf` | Siderúrgica Vale do Pará | Ligou os itens pela descrição do fornecedor, com 100% de semelhança. Converteu R$/t para R$/kg e barra de 6 m para metro. Avisou que 37 barras dão 222 m, e foram pedidos 217 |
| `cotacao_2026_0893_metalforte.pdf` | Distribuidora Metal Forte | Leu a tabela que continua na página 2. Achou o total de linha digitado errado (39.869,00 em vez de 39.689,00) e manteve o preço unitário, porque o total da proposta confirma o erro na linha |
| `scan_20261202_0915.pdf` | — | Avisou que é uma imagem escaneada, sem texto para ler |

**14 linhas** foram lançadas sem digitação. Com elas, o mapa recomenda a mesma compra que com as linhas digitadas à mão no projeto 5: dividir entre Vale do Pará e Aços Centro-Oeste, por **R$ 167.119,45**.

## Como sei que funciona

`testar_leitura.py` roda cinco grupos de testes:

1. **Peças:**
   - números no formato brasileiro;
   - dígito do CNPJ;
   - conversão de unidades;
   - semelhança de descrições.
2. **Cabeçalho:** número, pagamento, entrega, frete, validade e data por extenso de cada PDF.
3. **A prova principal:** as 14 linhas lidas dos PDFs são **iguais, uma a uma,** às 14 digitadas à mão na planilha do projeto 5, e o mapa chega à mesma recomendação.
4. **Alertas:** total de linha errado, quantidade diferente, item não cotado e PDF escaneado.
5. **Cadastro:** com o fornecedor fora do cadastro, a proposta não entra no mapa.

```powershell
python testar_leitura.py
```

## Tecnologias

- **Python 3:** pypdf (texto e posição), openpyxl e sqlite3.
- **Leitura de layouts:** expressões regulares para os rótulos.
- **Painel:** HTML e SVG, sem bibliotecas externas.
- **PDFs de exemplo:** impressos pelo Edge em modo invisível, como o relatório do projeto 3.

## Como levar para uma empresa de verdade

- **Propostas escaneadas:** um OCR, como o Tesseract, transforma a imagem em texto, e daí em diante o leitor é o mesmo. Vale pedir aos fornecedores o PDF gerado pelo sistema deles, que vem com texto.
- **Tabela de equivalência:** quando o comprador confirma que "CHAPA A36 4,75MM" é o M002, isso pode ser guardado por fornecedor, e na próxima proposta a ligação é direta.
- **Caixa de e-mail:** os PDFs podem ser baixados de uma pasta do e-mail de compras ou do portal de cotações.
- **Outros documentos:** o mesmo método (texto com posição, rótulos e tabela pelo cabeçalho) serve para boletos, faturas de serviço, extratos e laudos.
