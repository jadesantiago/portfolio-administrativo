# Vencimentos de RH e segurança do trabalho

Confere, para cada funcionário ativo, o exame médico periódico (ASO) e os treinamentos de NR que o cargo exige. Mostra quem está impedido de fazer o quê hoje, monta a agenda dos próximos 90 dias com as turmas de reciclagem já agrupadas e gera os avisos para os setores e um arquivo para a agenda do Outlook ou do Google.

## O problema

Numa metalúrgica, quase todo mundo da produção precisa de pelo menos um treinamento de NR, e todo mundo precisa do ASO em dia:

| Item | Para quem | Validade |
|---|---|---|
| ASO periódico | Todos | Anual, conforme o PCMSO |
| NR-10 (eletricidade) | Engenheiro eletricista, eletricistas, técnicos | Reciclagem a cada 2 anos |
| NR-12 (máquinas) | Soldadores, caldeireiros, torneiros, montadores, pintores | 2 anos, pela política da empresa |
| NR-35 (altura) | Montagem externa e assistência técnica | Reciclagem a cada 2 anos |

O controle costuma ficar numa planilha que alguém olha de vez em quando. Os problemas aparecem tarde:

- o soldador continua operando máquina com a NR-12 vencida há dois meses;
- cada pessoa vence num mês diferente, e a empresa contrata uma turma para cada uma, pagando o instrutor várias vezes;
- o líder do setor só descobre no dia que alguém precisa sair para fazer o exame.

## A solução

```powershell
python vencimentos.py
```

Para simular outra data:

```powershell
python vencimentos.py --hoje 2027-03-01
```

### O que o script faz

1. **Classifica cada item** de cada pessoa: vencido, sem registro, vence em até 30 dias, vence em 31 a 60 dias, em dia ou não exigido pelo cargo.
2. **Aponta os impedimentos.** Treinamento de NR vencido ou sem registro vira uma frase direta: "não pode operar máquinas e equipamentos", "não pode trabalhar em altura".
3. **Mede a disponibilidade de cada setor.** Quantas pessoas do setor podem fazer todas as atividades do cargo hoje.
4. **Monta a agenda de 90 dias:**
   - **exames:** 15 dias antes do vencimento, ou no próximo dia útil para quem já está atrasado;
   - **turmas:** uma por NR, com todos que vencem nos próximos 90 dias. Quem ainda está no prazo recicla antes, e a empresa contrata o instrutor uma vez só. Se alguém já está vencido, a turma é marcada para a semana seguinte.
5. **Calcula o custo previsto** com uma tabela de preços de referência por pessoa, que fica no topo do script para ajustar.

### O que sai

- **`saida/painel.html`**: painel visual com três abas:
  - **Pendências de hoje:** disponibilidade por setor e a lista de quem precisa de ação;
  - **Agenda:** vencimentos dos próximos 12 meses, turmas sugeridas e exames a agendar;
  - **Matriz por pessoa:** a matriz de treinamentos, com filtro por setor, por situação e busca.
- **`saida/vencimentos_<data>.xlsx`**: abas Resumo, Impedimentos, Agenda, Matriz (células coloridas pela situação) e Setores.
- **`saida/agenda_vencimentos.ics`**: exames e turmas para importar no Outlook ou no Google Agenda, com lembrete 3 dias antes.
- **`saida/avisos/<setor>.txt`**: um aviso por setor para o responsável, com as pendências e as datas em que cada pessoa precisa ser liberada.

## Resultado na base da Metalúrgica Modelo (referência 02/12/2026)

| | |
|---|---|
| Pessoas ativas | 53 |
| Totalmente regulares | 39 (73,6%) |
| Impedidas de alguma atividade | **6**: 4 sem NR-12 válida, 1 sem NR-10, 1 sem NR-35 |
| ASO em atraso | **9**, um deles com 65 dias |
| Setor mais afetado | Assistência técnica, com 1 de 2 técnicos sem poder trabalhar em altura. Caldeiraria tem 3 de 14 pessoas sem poder operar máquinas |
| Agenda de 90 dias | 22 exames e 3 turmas (NR-10, NR-12 e NR-35) com 9 pessoas |
| Custo previsto | R$ 5.180 |
| Mês mais carregado | fev/2027, com 8 vencimentos |

## Como sei que funciona

`testar_vencimentos.py` roda cinco grupos de testes:

1. **Consulta independente.** ASO em atraso e NR vencidas conferem com consultas SQL feitas no próprio teste. A soma dos setores fecha com o total.
2. **Regras nas bordas.** Vence hoje, em 30, 31, 60 e 61 dias, sem registro e não exigido. Um funcionário fabricado com NR-10 sem registro e NR-35 vencida aparece impedido das duas atividades.
3. **Agenda completa.** Todo item que vence nos próximos 90 dias está na agenda exatamente uma vez. Nenhuma data cai no fim de semana ou no passado, e o custo bate com a tabela de preços.
4. **Arquivo de agenda.** Um evento por exame e por turma, com o fim de linha que o formato exige.
5. **Data futura.** Rodando em 01/03/2027 sem nenhuma renovação, as pendências só aumentam (de 9 para 22 ASO em atraso).

```powershell
python testar_vencimentos.py
```

## Tecnologias

Python 3 com `sqlite3` e openpyxl. O arquivo de agenda é montado à mão no formato iCalendar, sem biblioteca extra.

## Como levar para uma empresa de verdade

- **Dados:** trocar a consulta de `ler_funcionarios()` pela exportação do sistema de folha ou pela planilha do SESMT.
- **Regras:** os itens, as validades e os preços ficam no topo do script. Para incluir NR-33 (espaço confinado) ou NR-11 (empilhadeira), basta acrescentar uma linha em `ITENS`.
- **Rotina:** agendar para toda segunda-feira e mandar os avisos por e-mail aos líderes de setor.
- **Feriados:** a agenda hoje só pula fins de semana. Uma lista de feriados municipais é o próximo passo.
