# Pipeline de Relatórios de Call Center — Asterisk CDR → n8n → PDF

![n8n](https://img.shields.io/badge/n8n-EA4B71?style=flat&logo=n8n&logoColor=white)
![MySQL](https://img.shields.io/badge/MySQL%20%2F%20MariaDB-4479A1?style=flat&logo=mysql&logoColor=white)
![PostgreSQL](https://img.shields.io/badge/PostgreSQL-4169E1?style=flat&logo=postgresql&logoColor=white)
![JavaScript](https://img.shields.io/badge/JavaScript-F7DF1E?style=flat&logo=javascript&logoColor=black)
![Google Apps Script](https://img.shields.io/badge/Google_Apps_Script-4285F4?style=flat&logo=google&logoColor=white)
![Asterisk](https://img.shields.io/badge/Asterisk-CDR-FF7A00?style=flat)
![QuickChart](https://img.shields.io/badge/QuickChart.io-gráficos-6f42c1?style=flat)

Automação ponta a ponta que transforma o CDR (Call Detail Record) de uma central Asterisk/FreePBX em relatórios executivos em PDF — diário, semanal e mensal, segmentados por setor — entregues por e-mail sem nenhuma intervenção manual.

Este README não é um manual de instalação. É um registro técnico de como o pipeline foi projetado, os bugs de dados reais que ele já pegou (e como foram diagnosticados), e as decisões de arquitetura por trás da versão atual.

## Sumário

- [Arquitetura](#arquitetura)
- [Destaques técnicos](#destaques-técnicos)
- [Stack](#stack)
- [Estrutura do repositório](#estrutura-do-repositório)

## Arquitetura

```mermaid
flowchart LR
    A[("Asterisk PBX<br/>tabela cdr")] -->|MySQL| B["n8n · workflow núcleo<br/>parametrizado por período"]
    A2[("Banco interno<br/>ramais da equipe")] -->|SQL| B
    A3[("Contact Manager<br/>Asterisk")] -->|MySQL cross-db| B
    I["n8n · workflow agendador<br/>3 gatilhos (dia / semana / mês)"] -->|Execute Workflow| B
    B --> C["Code Node<br/>agrega por setor"]
    C -->|Append Row| D[("Google Sheets<br/>1 aba por período")]
    D --> E["Apps Script<br/>lê última linha por setor"]
    E --> F["QuickChart.io<br/>gráficos PNG"]
    E --> G["HTML → PDF<br/>Google Drive"]
    G --> H["E-mail com anexo"]
```

Dois workflows n8n, não três fluxos duplicados (ver [#3](#3-de-3-fluxos-duplicados-a-2-fluxos-parametrizados) abaixo):

- **Agendador** — só os 3 gatilhos de tempo + cálculo da janela de datas de cada período, chamando o núcleo via `Execute Workflow`.
- **Núcleo** — a lógica de verdade: 5 queries MySQL/Postgres, agregação em JavaScript, gravação no Sheets. Não sabe se está rodando o relatório diário, semanal ou mensal — recebe isso como parâmetro.

Do lado do Google, três módulos de Apps Script período-específicos (diário/semanal/mensal) consomem um módulo comum de helpers — parsing de coluna, formatação, geração de gráfico e montagem de PDF são escritos uma vez só.

## Destaques técnicos

Meses de operação real geram bugs que não aparecem em nenhum ambiente de teste. Os itens abaixo são casos reais, diagnosticados com queries de verificação direto no banco de produção antes e depois de cada correção — não "deveria funcionar agora", mas números comparados.

### 1. Perda silenciosa de ~19% das chamadas de entrada

Uma auditoria comparando o relatório diário com o CDR bruto mostrou que chamadas de entrada **totalmente não atendidas** (nenhum ramal respondeu) desapareciam do relatório inteiro — não caíam no contador de "não atendidas", simplesmente não existiam em lugar nenhum.

Causa: o `ramal` de uma chamada de entrada só era extraído a partir da perna com `disposition = 'ANSWERED'`. Sem atendimento, esse valor virava `NULL` — e um filtro `WHERE ramal REGEXP '...'` a jusante descartava a linha inteira antes de qualquer agregação por setor.

```sql
-- antes: NULL quando ninguém atende → linha descartada no WHERE
SUBSTRING(SUBSTRING_INDEX(
  MAX(CASE WHEN disposition = 'ANSWERED' AND billsec > 0
           THEN dstchannel END), '@', 1), 7) AS ramal

-- depois: fallback garante setor mesmo sem atendimento
COALESCE(
  SUBSTRING(SUBSTRING_INDEX(MAX(CASE WHEN disposition = 'ANSWERED'
             AND billsec > 0 THEN dstchannel END), '@', 1), 7),
  SUBSTRING(SUBSTRING_INDEX(MAX(dstchannel), '@', 1), 7)
) AS ramal
```

Validado rodando a mesma contagem direto no banco antes/depois: **8 de 42 chamadas do dia (19%) estavam sendo descartadas.**

### 2. O fallback resolvia um bug e criava outro

A correção acima teve um efeito colateral: o mesmo fallback, reaproveitado sem pensar na query de **ranking por ramal**, passou a atribuir chamadas nunca atendidas a um ramal escolhido só por ordenação alfabética de string do canal — um ramal que não tem nenhuma ligação real no CDR aparecia no pódio do relatório.

Correção em duas partes: reverter o fallback só nessa query específica (as agregações por setor continuam usando o fallback, que ali é correto) e criar um indicador explícito — **"Não atendida por nenhum ramal"** — em vez de silenciosamente inventar um responsável.

### 3. De 3 fluxos duplicados a 2 fluxos parametrizados

A primeira versão triplicava a mesma cadeia de ~8 nós (5 queries + agregação) uma vez por período. Consequência prática: o bug do item 1 precisou ser corrigido três vezes — e da primeira vez, uma cópia ficou pra trás.

Refatorado pro padrão de sub-workflow do n8n: um workflow **núcleo**, parametrizado por período/janela de datas via `Execute Workflow Trigger`, chamado por um workflow **agendador** com só os 3 gatilhos e o cálculo de datas. A query de série temporal (por dia da semana / por dia do mês) também foi unificada — uma só, agrupada por data, com o rótulo (dia da semana vs. dia do mês) derivado em JavaScript conforme o período.

Resultado: de ~24 nós de consulta duplicados para 6, e de 3 Code Nodes quase-idênticos para 1.

### 4. Bug de performance introduzido pelo próprio refactor

Depois da consolidação, uma execução que antes levava segundos passou a não terminar em 4+ minutos. Causa: uma expressão `{{ $json.campo }}` que dependia do item atravessar intacto um nó intermediário do Google Sheets — que não garante passthrough dos campos originais. O filtro de data das 5 queries silenciosamente virava vazio, e cada uma varria a tabela inteira.

Corrigido trocando a referência para `{{ $('nó de origem').first().json.campo }}` — busca o valor direto na origem, independente do que os nós no meio fazem com o item. Mesmo princípio já usado (corretamente) em outro nó do mesmo workflow; só não tinha sido aplicado de forma consistente.

### 5. Enriquecimento de contato via join entre bancos

O card "número externo que mais ligou" mostrava só o telefone cru. Cruzado com a agenda de contatos do próprio Asterisk (schema separado, mesma instância MySQL, join entre bancos) — números salvos em formatos inconsistentes (com/sem código de país, com/sem DDD, 8 a 15 dígitos). Resolvido casando pelos últimos 8 dígitos em vez de tentar normalizar pra um formato exato.

### 6. Apps Script modularizado — e um bug pego na revisão

Dividido em um módulo comum (parsing, formatação, gráficos, montagem de bloco reutilizável) e três módulos período-específicos, eliminando três cópias de ~250 linhas quase idênticas. Uma consolidação seguinte nesse mesmo módulo introduziu um bug sutil — o assunto dos e-mails semanal e mensal passou a sair com o texto "Relatório **Diário**" — porque um campo de configuração que parecia genérico (`assunto`) na verdade guardava texto específico do período. Corrigido separando "quem recebe" (de fato compartilhado) de "qual o assunto" (de fato específico por período).

## Stack

| Camada | Tecnologia |
|---|---|
| Fonte de dados | Asterisk / FreePBX (CDR), MySQL/MariaDB |
| Cadastro interno | PostgreSQL |
| Orquestração | n8n (self-hosted), com padrão sub-workflow (`Execute Workflow`) |
| Agregação | JavaScript (Code Node) |
| Armazenamento intermediário | Google Sheets |
| Geração de PDF | Google Apps Script, HTML → PDF |
| Gráficos | QuickChart.io (Chart.js via API, POST para evitar limite de URL) |
| Entrega | Gmail (MailApp), gatilhos agendados |

## Estrutura do repositório

```
.
├── js/
│   ├── rl05a - ... nucleo de extracao e envio.json   # workflow n8n núcleo (SQL + agregação + gravação)
│   └── rl05b - ... agendamento.json                  # workflow n8n agendador (3 gatilhos + Execute Workflow)
└── google/
    ├── appscript_comum.gs        # helpers compartilhados: parsing, formatação, gráficos, PDF
    ├── appscript_pdf_diario.gs   # setores, e-mail e HTML específicos do diário
    ├── appscript_pdf_semanal.gs  # idem, semanal
    └── appscript_pdf_mensal.gs   # idem, mensal
```

Os workflows n8n usam placeholders (`SUA_CREDENCIAL_MYSQL_ID`, `SEU_SPREADSHEET_ID`, etc.) no lugar de IDs de credencial, planilha e pasta reais — substitua pelos seus antes de importar.