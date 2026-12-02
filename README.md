# Portfólio de automação administrativa

Sete projetos que automatizam rotinas administrativas de uma indústria: fiscal, financeiro, comercial, RH e segurança do trabalho, compras e PCP. Cada projeto resolve um problema real do dia a dia de um escritório, mostra o resultado numa planilha e num painel, e vem com testes que provam que as contas estão certas.

**Veja os painéis funcionando:** https://jadokih.github.io/portfolio-administrativo/

Todos usam a mesma empresa fictícia, a **Metalúrgica Modelo Ltda.**, de Pará de Minas (MG), que fabrica equipamentos e fábricas de ração animal. A base de dados foi gerada por script e inclui de propósito os problemas que aparecem numa empresa de verdade: nota com preço diferente do pedido, boleto pago duas vezes, exame médico vencido, compra sem cotação, cadastro incompleto.

## Os projetos

| # | Projeto | O que faz |
|---|---|---|
| 01 | [Conferência de NF-e de entrada](projetos/01-conferencia-nfe/) | Lê os XML das notas fiscais, confere com o cadastro e com o pedido de compra, e só libera para pagar o que está certo |
| 02 | [Contas a pagar com conciliação bancária](projetos/02-contas-a-pagar-conciliacao/) | Casa o extrato do banco (OFX) com os títulos e aponta o que não fechou: pagamento em dobro, conta esquecida, tarifa não lançada |
| 03 | [Relatório comercial para a diretoria](projetos/03-relatorio-comercial/) | Relatório mensal em PDF que se escreve sozinho: indicadores, gráficos e texto que muda conforme os números |
| 04 | [Vencimentos de RH e segurança do trabalho](projetos/04-vencimentos-rh-sst/) | ASO e treinamentos de NR de cada funcionário, quem está impedido hoje, agenda de 90 dias com turmas agrupadas e avisos por setor |
| 05 | [Mapa comparativo de cotações](projetos/05-mapa-cotacoes/) | Compara propostas pelo custo de verdade (prazo de pagamento, frete, entrega) e recomenda a melhor divisão da compra |
| 06 | [Previsão de compras pela estrutura do produto (MRP)](projetos/06-mrp-previsao-compras/) | Da carteira de pedidos até o que comprar, quanto e quando, com desenho 3D dos equipamentos |
| 07 | [Leitura de propostas em PDF](projetos/07-leitura-propostas-pdf/) | Lê propostas de fornecedores em qualquer layout, confere as contas e lança no mapa de cotações sem digitação |

Os projetos se conectam como na empresa de verdade. O MRP (06) gera a solicitação de compra. As propostas chegam em PDF e são lidas pelo projeto 07, que alimenta o mapa de cotações (05). A nota fiscal da compra é conferida no projeto 01 e o pagamento é conciliado no projeto 02.

## Como cada projeto está organizado

```
projetos/NN-nome/
  README.md            o problema, a solução, o resultado e como levar para uma empresa de verdade
  <script>.py          o programa
  testar_<...>.py      os testes
  painel_modelo.html   o modelo do painel (quando há painel)
  entrada/             arquivos de exemplo (quando o projeto lê arquivos)
  saida/               o que o programa gerou: planilhas Excel, painel HTML, PDF, avisos
```

As saídas já geradas estão na pasta `saida/` de cada projeto. Os painéis podem ser abertos direto no [site do portfólio](https://jadokih.github.io/portfolio-administrativo/).

## Como rodar

Python 3.11 ou mais novo:

```powershell
pip install -r requirements.txt
```

```powershell
cd projetos\05-mapa-cotacoes
```

```powershell
python mapa_cotacoes.py
```

```powershell
python testar_mapa.py
```

- **PDFs:** o relatório (03) e as propostas de exemplo (07) são impressos com o Microsoft Edge ou o Google Chrome em modo invisível.
- **Base:** a base fictícia pode ser recriada com `python base-de-dados/gerar_base.py`.

## A base de dados

A pasta [`base-de-dados`](base-de-dados/) tem a empresa fictícia completa em SQLite, Excel e CSV:

- clientes, fornecedores e funcionários;
- produtos e estrutura dos produtos;
- pedidos de venda e de compra;
- notas fiscais e XML de NF-e;
- contas a pagar e a receber;
- extrato bancário, CRM, licenças ambientais e resíduos.

O [gabarito](base-de-dados/GABARITO_ARMADILHAS.md) lista os problemas plantados na base, que os testes usam para conferir se cada projeto os encontra.

Nomes, CNPJs e CPFs são inventados. Os números têm dígitos verificadores válidos para servir nas validações, mas não identificam ninguém.

## Tecnologias

- **Python:** sqlite3, openpyxl, pypdf, xml.etree.
- **Painéis:** HTML, CSS e SVG, sem framework; Three.js no 3D do projeto 06.
- **Formatos:** Excel, PDF, CSV, OFX (extrato bancário), ICS (agenda) e XML de NF-e.
