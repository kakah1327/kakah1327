# Disparo de Indicadores – guia completo (v4.4.1)

Este guia substitui o fluxo antigo "IND - Disparo de Indicadores". Ele tem 4 peças:

| Peça | O que faz |
|---|---|
| `processar_indicadores.py` | Lê a exportação, cruza com a COLAB, aplica metas, classifica e gera e-mail, cartão e chaves. **Não envia nada.** |
| Lista `Disparos_Indicador_v2` | Controle de envio: impede reenvio e guarda a resposta de cada pessoa. |
| Fluxo 1 – `IND - Envio` | Lê a planilha do Python, confere a quantidade e envia os e-mails. |
| Fluxo 2 – `IND - Cartão Teams` | Para cada e-mail enviado, posta o cartão no Teams e grava a resposta. |

```
data.xlsx ─┐
COLAB ─────┼─► Python ─► Saida_PowerAutomate_ATUAL.xlsx (tabela tblDisparos)
metas ─────┘                         │
                                     ▼
                     Fluxo 1: trava ─► lista (chave) ─► e-mail ─► Status_Email = ENVIADO
                                                                        │
                                                                        ▼
                                          Fluxo 2: cartão Teams ─► espera ─► grava resposta
```

---

## Parte 0 – Antes de tudo

1. **Desligue o fluxo antigo**: Power Automate → Meus fluxos → `IND - Disparo de Indicadores` → **Desativar**. Não apague.
2. Confirme que a biblioteca do SharePoint está sincronizada no seu PC. O caminho esperado é:
   `C:\Users\<seu usuário>\Telefonica\Canal de Demandas - Aceleração TOP - Documentos`
   Se for outro, use `--raiz-sharepoint "<caminho>"` (Parte 1).

---

## Parte 1 – Python

### 1.1 Instalar (uma vez)
No terminal do VS Code:
```powershell
py -m pip install pandas openpyxl
```

### 1.2 Onde guardar o script
Salve `processar_indicadores.py` em
`...\Canal de Demandas - Aceleração TOP - Documentos\Central_de_Reports\Scripts\`.
Assim o SharePoint guarda o histórico de versões e o rollback é só "Restaurar versão anterior".

### 1.3 Entradas que o script procura
| Entrada | Onde | Observação |
|---|---|---|
| Exportação do painel | `Downloads\data.xlsx`, `data (1).xlsx`… | Usa a **mais recente válida**. Precisa das colunas Mês, Grupo, Operador e dos indicadores. |
| COLAB | `Central_de_Reports\Bases\COLAB_CONSOLIDADA.csv` ou `.xlsx` | Colunas mínimas: NOME, MATRICULA, EMAIL, GRUPO. Opcionais: SUPERVISOR, início/fim de vigência, status. **Não precisa** de coluna de e-mail do supervisor. |
| Metas | `Central_de_Reports\Bases\metas.xlsx` | Colunas Visão, Indicador, Direção (+ Unidade). Meta em uma coluna por mês (`nov/2026`) **ou** colunas Competência + Meta, e a coluna **Meta padrão** para quando o mês estiver vazio. |

Se algum arquivo estiver em outro lugar, informe com `--colab "<caminho>"` / `--metas "<caminho>"`.
Se uma coluna tiver outro nome, o script para e mostra as colunas que encontrou. Aí basta
acrescentar o nome na lista `ALIAS_...` no topo do script.

### 1.4 Rodar
```powershell
cd "$env:USERPROFILE\Telefonica\Canal de Demandas - Aceleração TOP - Documentos\Central_de_Reports\Scripts"
py processar_indicadores.py --competencia nov/2026
```
Sempre informe `--competencia`. Sem ela, o script usa a mais recente do arquivo e avisa no log.

Para escolher as 5 pessoas do piloto (senão ele escolhe 5 casos de grupos e classificações diferentes):
```powershell
py processar_indicadores.py --competencia nov/2026 --piloto-chaves CHAVE1,CHAVE2,CHAVE3,CHAVE4,CHAVE5
```

### 1.5 Saídas (em `Central_de_Reports\Saidas\Saidas_Indicadores`)
| Arquivo | Uso |
|---|---|
| `Indicadores_nov-2026_AAAAMMDD_HHMMSS.xlsx` | Histórico de cada execução. Nunca é sobrescrito. |
| `Saida_PowerAutomate_ATUAL.xlsx` | **O Power Automate lê este.** Sobrescrito a cada execução. |
| `log_ultima_geracao.txt` | Resumo da última execução. |

Abas: `Resumo_Disparo`, `Resultado_Indicadores`, `Saida_PowerAutomate` (tabela **tblDisparos**, só elegíveis), `Inconsistencias`, `Auditoria`, `Auditoria_Vinculos`, `Cargos_COLAB`.

### 1.6 Regras aplicadas
- Remove linhas `Total`.
- Cruza com a COLAB **vigente** por nome normalizado (sem acento, maiúsculas, espaços simples) + grupo.
- Bloqueia: `NAO_LOCALIZADO_COLAB`, `GRUPO_DIVERGENTE`, `AMBIGUO` (mesmo nome e grupo com 2 matrículas), `CADASTRO_SEM_MATRICULA`, `EMAIL_INVALIDO`, `DUPLICADO_NA_EXPORTACAO`, `GRUPO_SEM_VISAO_DE_META`, `SEM_INDICADOR_AVALIADO`, `CHAVE_DUPLICADA`.
- Sem supervisor no registro: procura em outro registro vigente da mesma matrícula. Se não achar, a pessoa **recebe** o resultado e `NOTIFICAR_SUPERVISOR = NAO`.
- **E-mail do supervisor**: localizado pelo **nome do supervisor** na própria COLAB (cadastro vigente primeiro; se não houver, qualquer cadastro). Se o nome tiver mais de um e-mail (`SUPERVISOR_AMBIGUO`) ou não existir (`SUPERVISOR_NAO_LOCALIZADO_NA_COLAB`), o supervisor não é notificado. A origem fica em `Auditoria_Vinculos › ORIGEM_EMAIL_SUPERVISOR`.
- **Meta do mês**; se estiver vazia, usa a **Meta padrão**. A origem fica em `Resultado_Indicadores › ORIGEM_META`.
- **Indicadores**: `% Aderência` casa com `Aderência`, `% Pausa` com `Pausa` (o `%` e os acentos são ignorados). Nomes realmente diferentes vão em `DE_PARA_INDICADORES`. Indicadores da exportação sem meta aparecem na aba Auditoria (`Indicadores sem meta – <visão>`).
- **Escopo** (`GRUPOS_ESCOPO`): ATENDIMENTO SUPORTE GN CS TOP B2B, CHAT B2B, FIDELIZACAO TOP FIXA B2B, FIDELIZACAO TOP MOVEL B2B, TOP CLASS B2B e TOP CONVERGENTE B2B (TOP CLASS e TOP CONVERGENTE usam a visão **TOP – Eficiência**). Os 5 do piloto são só uma amostra. Outros grupos ficam `GRUPO_FORA_DO_ESCOPO`; Minhas Solicitações continua bloqueado.
- **Supervisores não recebem, pelo CARGO**: só fica `SUPERVISOR_NAO_RECEBE` quem tem, no **próprio** cadastro da COLAB, o cargo **SUPERVISOR** (lista `CARGOS_SUPERVISAO`). Aparecer na coluna SUPERVISOR de outra pessoa **não** bloqueia ninguém. A aba **Cargos_COLAB** lista todos os cargos distintos (com quantidade), marca os aprovados e sinaliza em `REVISAR` os que parecem liderança e não estão na lista. Nome e cargo aparecem em Resumo_Disparo e Auditoria_Vinculos. Sem coluna CARGO na COLAB, ninguém é bloqueado como supervisor (aviso no log e na Auditoria).
- **Contagem de metas** por pessoa: `QTD_AVALIADOS`, `QTD_ATINGIDOS`, `QTD_NAO_ATINGIDOS` e `PERC_METAS_ATINGIDAS` (nas abas Resumo_Disparo e Saida_PowerAutomate, no e-mail e no cartão).
- Resultado **igual** à meta = atingida. Indicador vazio ou sem meta não entra na conta.
- Classificação: todas atingidas = `BOM_RESULTADO`; algumas = `ATENCAO`; nenhuma = `REQUER_ATUACAO`.
- Meta de percentual digitada como `85` é lida como `85%`.
- `CHAVE_DISPARO` = SHA-256 de competência + matrícula + grupo. O cartão leva só a chave (sem matrícula ou e-mail).

De-para de grupos (no topo do script, `MAPA_GRUPO_VISAO`). Cada grupo aponta para o **nome
completo da visão como está na coluna Visão do metas.xlsx**. A comparação é exata (ignora só
acento e maiúscula). Se o metas usar o próprio nome do grupo como visão, ele é reconhecido
sozinho. Grupo cuja visão não for achada fica bloqueado com `GRUPO_SEM_VISAO_DE_META`, e a aba
Auditoria lista todas as visões que existem no metas.xlsx para você copiar o nome certo.

| Grupo | Visão no metas.xlsx |
|---|---|
| ATENDIMENTO SUPORTE GN CS TOP B2B | Suporte GN – Eficiência |
| FIDELIZACAO TOP FIXA B2B | Fidelizar Fixa – Eficiência |
| FIDELIZACAO TOP MOVEL B2B | Fidelizar Móvel – Eficiência |
| MINHAS SOLICITACOES B2B | Minhas Solicitações – Resultado (bloqueado) |
| TOP CLASS B2B e TOP CONVERGENTE B2B | TOP – Eficiência |
| CHAT B2B | Chat B2B – Eficiência |

Travessão (–) e hífen (-) são tratados como iguais. Cabeçalhos de meta no formato
`Meta nov/26` são reconhecidos. Colunas da exportação como `Percentual ABS`, `% Aderência`
e `TMT em segundos` casam com `ABS`, `Aderência` e `TMT`. Se o e-mail do supervisor for o
do próprio operador, o supervisor não é notificado (`SUPERVISOR_E_O_PROPRIO_OPERADOR`).

### 1.7 Conferência antes de disparar
1. Leia o `log_ultima_geracao.txt`: competência, elegíveis e classificações.
2. Abra a aba **Inconsistencias** e veja os bloqueados.
3. Confira 2 ou 3 pessoas na aba **Resultado_Indicadores** contra o painel.
4. **Feche o Excel** e espere o ícone do OneDrive ficar ✓ (sincronizado).

---

## Parte 2 – Lista no SharePoint

Site **CanaldeDemandas-AceleracaoTOP** → Novo → Lista → Lista em branco → nome **`Disparos_Indicador_v2`**.

| Coluna | Tipo |
|---|---|
| Title (já existe) | Mantém. Guarda `MODO|CHAVE_DISPARO`. |
| Competencia | Uma linha de texto |
| Grupo | Uma linha de texto |
| Classificacao | Uma linha de texto |
| Destinatario_Envio | Uma linha de texto |
| Modo | Uma linha de texto |
| Status_Email | Uma linha de texto |
| Status_Teams | Uma linha de texto |
| Resposta | Uma linha de texto |
| Respondido_Por | Uma linha de texto |
| Erro | Uma linha de texto |
| Comentario | Várias linhas de texto, **texto sem formatação** |
| Cartao_JSON | Várias linhas de texto, **texto sem formatação** |
| Data_Envio | Data e hora (incluir hora) |
| Data_Resposta | Data e hora (incluir hora) |

Depois:
1. Configurações da lista → **Colunas indexadas** → Criar índice → `Title`.
2. Configurações da lista → clique em **Title** → **Impor valores exclusivos: Sim**.
3. Permissões: só quem opera o processo (o cartão guarda o resultado de cada pessoa).

> "Texto sem formatação" é obrigatório em Cartao_JSON. Com texto formatado, o SharePoint
> envolve o JSON em HTML e o cartão quebra.

---

## Parte 3 – Fluxo 1: `IND - Envio`

Criar → **Fluxo da nuvem instantâneo** → gatilho **Disparar um fluxo manualmente**.

> Dê às ações **exatamente** os nomes em negrito. As expressões usam esses nomes.
> Para colar uma expressão: clique no campo → ícone **fx** → cole → Adicionar.

### 3.1 Gatilho – 4 entradas de texto
| Entrada | Exemplo |
|---|---|
| Modo | TESTE ou PRODUCAO |
| Competencia | nov/2026 |
| QtdEsperada | 5 no teste, número de elegíveis do log em produção |
| EmailTeste | seu e-mail |

### 3.2 Configuração (4 ações **Compose**)
Em cada uma: clique no campo → **fx** → digite a função e, dentro dos parênteses, escolha a entrada no conteúdo dinâmico.

| Nome | Expressão |
|---|---|
| **cfgModo** | `toUpper(trim(<Modo>))` |
| **cfgCompetencia** | `toLower(trim(<Competencia>))` |
| **cfgQtd** | `int(trim(<QtdEsperada>))` |
| **cfgEmailTeste** | `toLower(trim(<EmailTeste>))` |

### 3.3 **Obter_arquivo** – SharePoint › Obter metadados do arquivo usando caminho
- Endereço do Site: CanaldeDemandas-AceleracaoTOP
- Caminho do arquivo: `/Shared Documents/Central_de_Reports/Saidas/Saidas_Indicadores/Saida_PowerAutomate_ATUAL.xlsx`
  (use o ícone de pasta para navegar; o início do caminho pode aparecer como `/Documentos Compartilhados`).

> Por quê: o Python recria o arquivo a cada execução e o ID dele muda. Buscando pelo caminho,
> o fluxo sempre acha o arquivo atual.

### 3.4 **Listar_linhas** – Excel Online (Business) › Listar linhas presentes em uma tabela
- Local: CanaldeDemandas-AceleracaoTOP
- Biblioteca de Documentos: Documents
- Arquivo: **Inserir valor personalizado** → conteúdo dinâmico **Identificador** (de Obter_arquivo)
- Tabela: **Inserir valor personalizado** → digite `tblDisparos` (não escolha da lista)
- Configurações → **Paginação: Ativada**, Limite: `5000`

### 3.5 **Filtrar_elegiveis** – Operação de dados › Filtrar matriz
- De: `body('Listar_linhas')?['value']`
- Clique em **Editar no modo avançado** e cole:
```
@and(
  equals(trim(string(item()?['STATUS_PROCESSAMENTO'])), 'PRONTO_PARA_CONFERENCIA'),
  equals(toLower(trim(string(item()?['COMPETENCIA']))), outputs('cfgCompetencia')),
  or(
    equals(outputs('cfgModo'), 'PRODUCAO'),
    equals(trim(string(item()?['PILOTO'])), 'SIM')
  )
)
```

### 3.6 **Trava** – Condição (modo avançado)
```
@and(
  contains(createArray('TESTE', 'PRODUCAO'), outputs('cfgModo')),
  equals(length(body('Filtrar_elegiveis')), outputs('cfgQtd')),
  or(equals(outputs('cfgModo'), 'PRODUCAO'), contains(outputs('cfgEmailTeste'), '@'))
)
```
- **Falso** → ação **Encerrar**: Status `Falhou`, Código `TRAVA`, Mensagem
  `Modo, competência ou quantidade não conferem. Nada foi enviado.`
- **Verdadeiro** → próximo passo.

Ela barra: modo digitado errado, arquivo de outra competência, quantidade diferente da esperada
e teste sem e-mail de teste.

### 3.7 **Para_cada** – Aplicar a cada (dentro do Verdadeiro)
- Saída: `body('Filtrar_elegiveis')`
- Configurações → **Controle de simultaneidade: Desativado** (um envio por vez).

Dentro do loop, nesta ordem:

**1. Destinatario** – Compose
```
if(equals(outputs('cfgModo'), 'TESTE'), outputs('cfgEmailTeste'), toLower(trim(string(items('Para_cada')?['EMAIL_OPERADOR']))))
```

**2. Chave** – Compose
```
concat(outputs('cfgModo'), '|', trim(string(items('Para_cada')?['CHAVE_DISPARO'])))
```
O modo faz parte da chave: o que foi enviado no TESTE não bloqueia a PRODUCAO.

**3. Obter_itens** – SharePoint › Obter itens (lista `Disparos_Indicador_v2`)
- Consulta de Filtro: `concat('Title eq ''', outputs('Chave'), '''')`
- Contagem Superior: `1`

**4. Nao_enviado** – Condição: `length(body('Obter_itens')?['value'])` **é igual a** `0`
- **Falso**: deixe vazio (já foi enviado antes).
- **Verdadeiro**: as 4 ações abaixo.

**4a. Criar_item** – SharePoint › Criar item (lista `Disparos_Indicador_v2`)
| Campo | Valor |
|---|---|
| Title | `outputs('Chave')` |
| Competencia | `items('Para_cada')?['COMPETENCIA']` |
| Grupo | `items('Para_cada')?['GRUPO']` |
| Classificacao | `items('Para_cada')?['CLASSIFICACAO']` |
| Destinatario_Envio | `outputs('Destinatario')` |
| Modo | `outputs('cfgModo')` |
| Status_Email | `PROCESSANDO` |
| Cartao_JSON | `items('Para_cada')?['CARTAO_TEAMS_JSON']` |

**4b. Enviar_email** – Office 365 Outlook › Enviar um email de uma caixa de correio compartilhada (V2)
| Campo | Valor |
|---|---|
| Endereço da caixa de correio | `aceleraTOP.vivo.br@telefonica.com` |
| Para | `outputs('Destinatario')` |
| Assunto | `items('Para_cada')?['ASSUNTO_EMAIL']` |
| Corpo | `items('Para_cada')?['CORPO_EMAIL_HTML']` |
| CC / CCO | vazio |

> O dono da conexão precisa de permissão **Enviar como** na caixa aceleraTOP. Se não tiver,
> use **Enviar um email (V2)** com a conexão já logada como aceleraTOP.

**4c. Marcar_enviado** – SharePoint › Atualizar item
| Campo | Valor |
|---|---|
| Id | `outputs('Criar_item')?['body/ID']` |
| Title | `outputs('Chave')` |
| Status_Email | `ENVIADO` |
| Data_Envio | `utcNow()` |

**4d. Marcar_erro** – SharePoint › Atualizar item
- Mesmo Id e Title de Marcar_enviado; Status_Email `ERRO`; Erro `Falha no envio do e-mail`.
- Configurações → **Executar após**: desmarque "foi bem-sucedido", marque **falhou** e
  **atingiu o tempo limite** de **Enviar_email**.

Salve.

---

## Parte 4 – Fluxo 2: `IND - Cartão Teams`

Criar → **Fluxo da nuvem automatizado** → gatilho **SharePoint › Quando um item é criado ou modificado** → lista `Disparos_Indicador_v2`.

Gatilho → Configurações → **Condições de gatilho** → adicionar:
```
@and(equals(triggerOutputs()?['body/Status_Email'], 'ENVIADO'), empty(triggerOutputs()?['body/Status_Teams']))
```
Só roda depois que o e-mail saiu, e uma única vez por item.

**1. Marcar_aguardando** – SharePoint › Atualizar item
| Campo | Valor |
|---|---|
| Id | `triggerOutputs()?['body/ID']` |
| Title | `triggerOutputs()?['body/Title']` |
| Status_Teams | `AGUARDANDO` |

**2. Postar_cartao** – Microsoft Teams › Postar cartão adaptável em um chat ou canal e aguardar uma resposta
| Campo | Valor |
|---|---|
| Postar como | Bot do Flow |
| Postar em | Conversar com o bot do Flow |
| Destinatário | `triggerOutputs()?['body/Destinatario_Envio']` |
| Mensagem | `triggerOutputs()?['body/Cartao_JSON']` |
| Mensagem de atualização | `Resposta registrada. Obrigado!` |
| Deve atualizar o cartão | Sim |

Configurações → **Tempo limite**: `P7D` (7 dias).

**3. Gravar_resposta** – SharePoint › Atualizar item
| Campo | Valor |
|---|---|
| Id | `triggerOutputs()?['body/ID']` |
| Title | `triggerOutputs()?['body/Title']` |
| Status_Teams | `RESPONDIDO` |
| Resposta | `coalesce(body('Postar_cartao')?['submitActionId'], body('Postar_cartao')?['data']?['acao'])` |
| Comentario | `body('Postar_cartao')?['data']?['comentario']` |
| Respondido_Por | `body('Postar_cartao')?['responder']?['email']` |
| Data_Resposta | `utcNow()` |

**4. Marcar_sem_resposta** – SharePoint › Atualizar item
- Id e Title iguais; Status_Teams `SEM_RESPOSTA`.
- Executar após: **atingiu o tempo limite** de **Postar_cartao**.

**5. Marcar_erro_teams** – SharePoint › Atualizar item
- Id e Title iguais; Status_Teams `ERRO`; Erro `Falha ao postar cartão no Teams`.
- Executar após: **falhou** de **Postar_cartao**.

Salve. Cada pessoa vira uma execução separada do Fluxo 2, então quem demora a responder não
segura os outros.

> Em TESTE, os 5 cartões chegam no **seu** Teams (o Destinatario_Envio é o e-mail de teste).

---

## Parte 5 – Teste do piloto (critério de pronto)

1. Rode o Python com `--competencia nov/2026` e confira a Parte 1.7.
2. Fluxo 1 → Executar: Modo `TESTE`, Competencia `nov/2026`, QtdEsperada `5`, EmailTeste = seu e-mail.

| # | Teste | Esperado |
|---|---|---|
| 1 | Execução acima | 5 e-mails e 5 cartões no **seu** e-mail/Teams; 5 itens na lista com `ENVIADO` e `AGUARDANDO` |
| 2 | Rodar de novo igual | Nenhum e-mail novo |
| 3 | QtdEsperada `4` | Fluxo para na Trava; nada enviado |
| 4 | Competencia `out/2026` | Fluxo para na Trava; nada enviado |
| 5 | Clicar nos 3 botões (um em cada cartão) | Lista com `RESPONDIDO` e Resposta = `CONFIRMAR_LEITURA` / `DUVIDA` / `SOLICITAR_REVISAO` |
| 6 | Comparar 1 e-mail com a aba Resultado_Indicadores | Mesmos números |

Só passe para produção com os 6 itens OK.

## Parte 6 – Produção
1. Rode o Python da competência e confira (Parte 1.7).
2. Pegue o número de **elegíveis** no `log_ultima_geracao.txt`.
3. Fluxo 1: Modo `PRODUCAO`, Competencia `nov/2026`, QtdEsperada = elegíveis, EmailTeste vazio.
4. Acompanhe na lista: filtre `Status_Email = ERRO` e `Status_Teams = ERRO`.
5. Se cair no meio, rode de novo: quem já está na lista não recebe outra vez.

## Parte 7 – Problemas comuns
| Sintoma | Causa provável | O que fazer |
|---|---|---|
| Python: "coluna 'X' não encontrada" | Nome diferente no arquivo | Acrescentar o nome no `ALIAS_...` do topo do script |
| Python: "Feche o arquivo no Excel" | Saída aberta | Fechar e rodar de novo |
| Python: competência não está no arquivo | Exportação errada | Exportar de novo ou conferir `--competencia` |
| Fluxo 1 para na Trava | Quantidade/competência/modo | Conferir o log do Python e as entradas |
| Listar_linhas: tabela não encontrada | Tabela escolhida da lista (ID antigo) | Valor personalizado `tblDisparos` |
| Listar_linhas: arquivo bloqueado | Arquivo aberto ou sincronizando | Fechar o Excel, esperar o ✓ do OneDrive |
| Criar_item falha com "valor duplicado" | Chave já existe (proteção funcionando) | Nada; a pessoa já recebeu |
| Cartão não chega para alguém | E-mail diferente do login do Teams | Corrigir o e-mail na COLAB |

## Parte 8 – Rollback
- Python: SharePoint → `Central_de_Reports\Scripts` → `processar_indicadores.py` → Histórico de versões → Restaurar.
- Fluxos: desativar `IND - Envio` e `IND - Cartão Teams`. A lista fica como registro.

## Testes do script (para quem mexer no código)
```powershell
py -m pip install pytest
cd <pasta do script>
py -m pytest -q
```
