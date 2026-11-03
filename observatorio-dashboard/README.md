# Observatório Whisper Mail — painel

Painel em **um único arquivo HTML** para a planilha do Observatório (exportação da lista do SharePoint).

## Como usar

1. Baixe `dist/observatorio.html`.
2. Abra no navegador (Edge ou Chrome), com dois cliques. Não precisa de internet nem de servidor.
3. Arraste o `.xlsx` (ou `.csv`) do Observatório para a tela, ou clique em **Escolher arquivo**.

O arquivo é lido **só no navegador**: nenhum dado sai do computador. O teste automatizado confirma que a página não faz nenhuma requisição de rede.

## O que o painel mostra

| Aba | Conteúdo |
|---|---|
| Visão geral | Total de e-mails, % com algum alerta, % com oportunidade de comunicação, % pendente de análise da IA; volume e % de alerta por dia (por semana quando o período passa de 3 meses); alerta principal; incidência de cada coluna `Alerta_*` |
| Qualidade por pessoa | Ranking de supervisores e operadores pela **taxa** do indicador escolhido (com volume mínimo ajustável e a média geral como referência); comparação por fornecedor e modelo de trabalho; tipos de erro de comunicação |
| Temas e pendências | Tema do portal, motivo do contato, status de autorização, resolução e tipo de resposta, e onde estão as pendências da IA |
| Detalhe | Tabela com busca, opção "só com alerta" e exportação CSV do filtro atual |

Filtros globais: período, fornecedor, modelo de trabalho, supervisor, tema do portal e alerta principal.

## Regras de cálculo

- **Com algum alerta**: `Alerta_Principal` diferente de "Nenhum" **ou** qualquer coluna `Alerta_*` com "Sim".
- **Oportunidade de comunicação**: `Oportunidade_Comunicacao` diferente de "Nenhuma" e de vazio.
- **Pendente de análise da IA**: `Motivo_Contato` = "Análise pendente" **ou** `Tipo_Resposta` = "Pendente" **ou** `Oportunidade_Qualidade` = "Aguardando análise".
- **Data**: `Data_Email`; se estiver vazia, usa `Created`.
- **Operador**: `Email_Operador` em minúsculas; se for "Não Localizado", usa `Operador`.
- Nos rankings, "Não Localizado", "Não identificado", "Indeterminado" e vazio ficam de fora.
- As colunas são encontradas pelo nome, ignorando acento, maiúsculas e `_`. A ordem não importa, e colunas novas não quebram nada. Se faltar uma coluna usada pelo painel, aparece um aviso no topo.

## Desenvolvimento

```bash
npm install
npm run build        # gera dist/observatorio.html a partir de src/app.html
npm test             # build + planilha sintética de 25 mil linhas + teste no Chromium
```

As bibliotecas ficam embutidas no HTML: SheetJS 0.20.3 (versão corrigida, vinda do CDN oficial) para ler o Excel e Chart.js 4.4.1 para as linhas do tempo.
A planilha de teste (`test/gen-sample.mjs`) é **sintética**, com os mesmos nomes de coluna do arquivo real e nenhum dado real.
