# Listas SharePoint, models e mocks

## Como funciona

```
src/models/<lista>/<Modelo>.ts   → interface TS + colunas (nomes internos) + mapeamento REST → modelo
src/mocks/<lista>.mock.ts        → dados de teste com o mesmo tipo do modelo
src/common/ListRepository.ts     → lê a lista pelo modelo, ou devolve o mock se nenhuma lista foi escolhida
src/common/NspaListWebPart.ts    → base das Web Parts: seletor de lista + validação + loading/erro/vazio/mock
```

### Ao adicionar uma Web Part na página

A Web Part começa **sem fonte de dados** (`listId` vazio e `dataSource` indefinido):

- **Modo de edição** → painel "Data source" dentro da Web Part (`components/ListSetup`). Ele procura a lista do modelo no site atual, pela URL (`<site>/Lists/<Nome>`):
  - **a lista existe** → **Use this list** (conecta) ou **Use mock data**;
  - **a lista não existe** → **Create list** (cria a lista, as colunas do modelo na exibição padrão e os índices; `common/ListProvisioner.ts`) ou **Use mock data**;
  - **sem permissão "Gerenciar listas"** → o botão Create list fica desabilitado, com um aviso.
- **Modo de exibição** → só o texto "This web part has not been set up yet" (mock nunca aparece por acidente para os leitores).

Depois de configurada:
- `dataSource = 'mock'` → usa `src/mocks/` e mostra o aviso "Sample data".
- `listId` preenchido → lê a lista. Também dá para escolher outra lista no Property Pane (grupo **Data source**), com validação das colunas obrigatórias (`*`): uma lista incompatível é recusada.
- Limpar a lista no Property Pane → o painel de configuração volta a aparecer.

**Por script:** `scripts/Provision-NspaLists.ps1 -SiteUrl <site> [-SampleData]` cria as 15 listas/bibliotecas (e acrescenta colunas novas às que já existem) exatamente como nos modelos (útil para vários sites de uma vez) e, com `-SampleData`, carrega os dados dos mocks.

### Adicionar ou mudar uma coluna

1. Edite o modelo em `src/models/<lista>/` (`*_FIELDS`, `fields`, `select` e `fromItem`).
2. Ajuste o mock em `src/mocks/` se a interface mudou.
3. Atualize `scripts/Provision-NspaLists.ps1` e a tabela abaixo.

Nunca renomeie o nome interno de uma coluna já criada — o código lê pelo nome interno.

## Listas

| Lista (título sugerido) | Modelo | Mock | Web Part |
|---|---|---|---|
| Procurement Opportunities | `models/opportunities/Opportunity.ts` | `opportunities.mock.ts` | NSPA Opportunities, Opportunity cards |
| Celebrations | `models/celebrations/Celebration.ts` | `celebrations.mock.ts` | NSPA Celebrations & recognition |
| (qualquer biblioteca) | `models/documents/Document.ts` | `documents.mock.ts` | NSPA Featured documents |
| Supplier Registration Steps | `models/supplierSteps/SupplierStep.ts` | `supplierSteps.mock.ts` | NSPA Supplier registration progress |
| FAQ | `models/faq/FaqItem.ts` | `faq.mock.ts` | NSPA FAQ accordion |
| Highlights | `models/highlights/Highlight.ts` | `highlights.mock.ts` | NSPA Highlights carousel |
| Procurement KPIs | `models/kpis/Kpi.ts` | `kpis.mock.ts` | NSPA Procurement KPIs |
| NSPA Locations | `models/locations/Location.ts` | `locations.mock.ts` | NSPA World map |
| Supplier Requests | `models/supplierRequests/SupplierRequest.ts` | — (modo mock não grava) | NSPA Supplier request form |
| Controlled Documents (biblioteca) | `models/libraryDocuments/LibraryDocument.ts` | `libraryDocuments.mock.ts` | NSPA Document library |
| Qualquer lista (padrão *NSPA List*) | `models/listItems/ListItem.ts` | `listItems.mock.ts` | NSPA List: só colunas nativas; o editor escolhe as colunas da lista no painel |
| Qualquer lista do site | — (lê a coluna de agrupamento e a numérica escolhidas) | valores digitados no painel | NSPA Chart: agrupa os itens por uma coluna (Escolha, texto, pessoa, pesquisa, sim/não, data por dia/mês/ano) e mede contagem, soma ou média de uma coluna Número/Moeda |
| Issues Log | `models/issues/Issue.ts` | `issues.mock.ts` | NSPA Issues log |
| Announcements | `models/news/NewsItem.ts` | `news.mock.ts` | NSPA Announcements list |
| Site Pages (nativa) | `models/news/NewsItem.ts` (`NEWS_PAGES_LIST`) | `news.mock.ts` | NSPA News & announcements: só páginas publicadas como notícia (`PromotedState = 2`) |
| Events (calendário) | `models/events/EventItem.ts` | `events.mock.ts` | NSPA Events, NSPA Calendar |
| Quick Links | `models/quickLinks/QuickLink.ts` | `quickLinks.mock.ts` | NSPA Quick links |
| Hero | `models/hero/HeroItem.ts` | `hero.mock.ts` | NSPA Hero |
| Site Pages (nativa) | — (`SpRestService.getSitePages`, `common/PagePicker.ts`) | `branchPages.mock.ts`, `services.mock.ts` (só no workbench local) | NSPA In this branch e NSPA Services and tools: o editor escolhe e ordena as páginas no painel; o card de serviço mostra o título e a descrição (*Description*) da página |
| Discussions (quadro de discussão) | `models/discussions/Discussion.ts` | `discussions.mock.ts` | NSPA Discussion list |
| — (Pesquisa do SharePoint, não é lista) | `models/search/SearchResult.ts` | `search.mock.ts` | NSPA Search results |

`*` = obrigatória para a lista ser aceita no seletor.

### Procurement Opportunities

| Interno | Tipo | Índice | Observação |
|---|---|---|---|
| `Title` | Texto | — | Título do aviso |
| `NspaReference` | Texto | — | Ex.: `RFP-026` |
| `NspaType` * | Escolha: `RFP`, `FBO`, `NPO` | sim | |
| `NspaOwner` | Pessoa | — | |
| `NspaClosingDate` * | Data | **sim** | Primeiro filtro de toda consulta (listas > 5.000 itens) |
| `NspaStatus` * | Escolha: `Active`, `Pending`, `Closed`, `Overdue` | sim | |
| `NspaCategory` | Texto | — | Filtro "Category" |
| `NspaAudience` | Texto | — | Rótulo editorial. **Não** é permissão |
| `NspaNoticeUrl` | Hiperlink | — | "Open details" |
| `NspaDocumentUrl` | Hiperlink | — | "Open related document" |

Paginação por `$top` + token de continuação (`odata.nextLink`); o total é o `ItemCount` da lista.

### Celebrations

| Interno | Tipo | Índice | Observação |
|---|---|---|---|
| `Title` | Texto | — | Ex.: "5 years with the Agency" |
| `NspaCelebrationType` * | Escolha: `Birthday`, `Anniversary`, `Newcomer`, `Award` | — | Define a aba |
| `NspaSubtitle` | Texto | — | Ex.: "Daniel Morgan · 20 May" |
| `NspaEventDate` | Data | sim | Ordenação (mais recente primeiro) |
| `NspaPublished` * | Sim/Não | sim | Só itens publicados (consentimento) aparecem |

### Biblioteca de documentos

Qualquer biblioteca (modelo 101), só colunas nativas. Arquivos mais recentes (`Modified desc`, sem pastas); miniatura de `/_layouts/15/getpreview.ashx`, foto de `/_layouts/15/userphoto.aspx`.

### Supplier Registration Steps

| Interno | Tipo | Observação |
|---|---|---|
| `Title` | Texto | Nome da fase, ex.: "Source File" |
| `NspaStepState` * | Escolha: `Complete`, `Current`, `Upcoming` | |
| `NspaSortOrder` * | Número | Ordem das fases |

### FAQ

| Interno | Tipo | Observação |
|---|---|---|
| `Title` | Texto | Pergunta |
| `NspaAnswer` * | Várias linhas (texto simples) | Resposta |
| `NspaSortOrder` | Número | Ordem |

### Highlights

| Interno | Tipo | Observação |
|---|---|---|
| `Title` | Texto | Título do slide |
| `NspaImage` * | Hiperlink/Imagem (formato Imagem) | A **descrição** é o texto alternativo (vazia = decorativa) |
| `NspaLink` | Hiperlink | Destino do slide |
| `NspaSortOrder` | Número | Ordem |

### Procurement KPIs (um item por gráfico)

| Interno | Tipo | Observação |
|---|---|---|
| `Title` | Texto | Ex.: "Opportunities by type" |
| `NspaKpiValue` * | Texto | Valor de destaque: "24", "12 days", "82%" |
| `NspaChartType` * | Escolha: `Bars`, `Horizontal bars`, `Line`, `Donut`, `Pie` | Listas criadas antes de 2026-12-09 têm só `Bars`, `Line`, `Donut`: adicione as outras escolhas na coluna para usá-las |
| `NspaChartLabels` * | Texto | Separados por vírgula: `RFP,FBO,NPO` |
| `NspaChartValues` * | Texto | Números separados por vírgula: `12,7,5` |
| `NspaUnit` | Texto | Ex.: `%` |
| `NspaSortOrder` | Número | Ordem |

### NSPA Locations

| Interno | Tipo | Observação |
|---|---|---|
| `Title` | Texto | Rótulo curto: "Capellen (HQ)" |
| `NspaDescription` * | Texto | Anunciado ao selecionar: "Capellen, Luxembourg · Agency headquarters" |
| `NspaMapX` * | Número | Posição X no mapa (0–968 px da arte) |
| `NspaMapY` * | Número | Posição Y no mapa (0–320 px da arte) |

Somente locais **públicos**.

### Controlled Documents (biblioteca, modelo 101)

| Interno | Tipo | Índice | Observação |
|---|---|---|---|
| `NspaClassification` * | Texto | sim | Ex.: "Supplier guidance", "Internal policy" |

Nome, versão (`_UIVersionString`) e check-out (`CheckoutUser`) são colunas nativas. Só arquivos (`FSObjType eq 0`), mais recentes primeiro. Os links "+ New / Upload / All documents" abrem as páginas da própria biblioteca (ocultos no modo mock). Ative o controle de versão na biblioteca para a coluna Version ter sentido.

### Issues Log

| Interno | Tipo | Índice | Observação |
|---|---|---|---|
| `Title` | Texto | — | Descrição curta do problema |
| `NspaReference` | Texto | — | Ex.: `ISS-043`. Vazio = gerado do ID |
| `NspaOwner` | Pessoa | — | |
| `NspaPriority` | Escolha: `High`, `Medium`, `Low` | — | Mostrado ao lado do status |
| `NspaStatus` * | Escolha: `Active`, `Pending`, `Closed`, `Overdue` | **sim** | Filtro "Hide closed issues" |

"Updated" é o `Modified` do item.

### Announcements (notícias e anúncios)

| Interno | Tipo | Índice | Observação |
|---|---|---|---|
| `Title` | Texto | — | Título do artigo |
| `NspaPublishDate` * | Data | **sim** | Só aparece depois desta data |
| `NspaExpires` | Data | — | Some depois desta data (vazio = nunca) |
| `NspaCategory` | Texto | — | 1ª parte do rótulo: "Agency news" |
| `NspaAudience` | Texto | — | 2ª parte do rótulo: "All staff". **Não** é permissão |
| `NspaSource` | Texto | — | "Corporate Communications" |
| `NspaImage` | Hiperlink/Imagem | — | A descrição é o texto alternativo |
| `NspaLink` | Hiperlink | — | Página do artigo (vazio = card sem link) |
| `NspaSummary` | Texto (várias linhas) | — | Resumo sob o título (Announcements list) |
| `NspaPinned` | Sim/Não | — | Fixado no topo da aba Published, com o selo "Pinned" |

Lista customizada (não o modelo clássico "Anúncios") para termos as colunas do design. Para usar as notícias de Site Pages, aponte `NspaLink` para a página.

**NSPA Announcements list** (Figma `36:167`) lê a mesma lista: carrega os itens já publicados e separa no navegador **Published** (sem `NspaExpires` ou ainda não expirados; fixados primeiro) e **Archived** (expirados). Ordem "Newest first" / "Oldest first".

### Events (calendário, modelo 106)

Colunas nativas do calendário (`Title`, `EventDate`, `EndDate`, `Location`, `fAllDayEvent`) + `NspaEventCategory` (Opção: Briefing, Deadline, Agency update — a cor no calendário; a coluna nativa "Category" tem outras opções fixas). **NSPA Events** mostra eventos que ainda não terminaram (`EndDate ge agora`), do mais próximo ao mais distante. **Eventos recorrentes aparecem só pela primeira ocorrência.** "Add to calendar" baixa o `.ics` gerado pelo próprio SharePoint (`owssvr.dll`); no modo mock o arquivo é montado no navegador. A hora é a do navegador; o rótulo (ex.: `CET`) é configurável.

**NSPA Calendar** (Figma `36:150`): visão de mês ou semana (segunda a domingo); cada período é carregado com `EventDate lt fim and EndDate ge início`. Até 3 eventos por dia no mês ("+N more" abre a semana). Eventos de dia inteiro usam só a data (o SharePoint os devolve em UTC). Em telas pequenas a grade vira uma lista de dias.

**Painel lateral:** clicar num evento abre um painel com categoria, data/hora, local e a descrição (coluna nativa `Description`, convertida em texto), e os botões *Add to calendar* (`.ics` do `owssvr.dll`), *Open in SharePoint* (`DispForm.aspx`) e *Edit in SharePoint* (`EditForm.aspx`). **New event** abre um formulário no painel (título, categoria, dia inteiro, início/fim, local, descrição) e grava na lista via REST; eventos de dia inteiro são gravados como 00:00–23:59 UTC, como faz o formulário do SharePoint. O botão só aparece para quem pode adicionar itens no site (o servidor confere a permissão da lista). No modo mock o evento novo aparece na página mas não é salvo.

### Quick Links

| Interno | Tipo | Observação |
|---|---|---|
| `Title` | Texto | Texto do link |
| `NspaUrl` * | Hiperlink | Destino |
| `NspaIcon` | Escolha: `world`, `file`, `brief`, `headset`, `people`, `shield`, `calendar` | Ícones do Figma (vazio = `file`) |
| `NspaNewTab` | Sim/Não | Abre em nova aba (sistemas externos) |
| `NspaSortOrder` | Número | Ordem |

### Hero (destaque + 2 blocos)

| Interno | Tipo | Observação |
|---|---|---|
| `Title` | Texto | Título |
| `NspaImage` * | Hiperlink/Imagem | A descrição é o texto alternativo (vazia = decorativa) |
| `NspaEyebrow` | Texto | "Featured / Agency overview", "Programmes" |
| `NspaDescription` | Várias linhas | Só no destaque (some no celular, como no Figma) |
| `NspaLinkText` | Texto | Só no destaque: "Discover our mission" |
| `NspaLink` | Hiperlink | Destino (no bloco, o bloco inteiro é o link) |
| `NspaSortOrder` | Número | **1 = destaque, 2 e 3 = blocos** |

### Discussions (quadro de discussão, modelo 108)

Web Part **NSPA Discussion list** (Figma `36:161`). Cada discussão é uma pasta (`FSObjType eq 1`) com as colunas nativas `Title`, `Body`, `Author`, `Created`, `DiscussionLastUpdated`, `LastReplyBy`, `Folder/ItemCount` (respostas: o REST do 2019/SE não expõe `ItemChildCount`), `IsQuestion` e `BestAnswerId`, mais uma coluna nossa:

| Interno | Tipo | Observação |
|---|---|---|
| `NspaPinned` | Sim/Não | Fixado no topo, selo "Pinned" |

Status (um selo por tópico, nesta ordem): **Pinned** → **Answered** (tem melhor resposta) → **Open** (tem respostas) → **Unanswered** (nenhuma resposta). As abas *All topics / My topics* (autor = usuário atual) */ Unanswered* e a ordem (*Latest activity / Newest topics / Most replies*) filtram os tópicos carregados (até "Number of topics to load"), no navegador. O Figma mostra o departamento do autor; o quadro não guarda isso, então a linha mostra autor · data de criação.

**Painel lateral:** clicar no título de um tópico abre um painel com status, autor, última atividade, a mensagem inicial e as respostas diretas (itens com `ParentItemID` = id do tópico, da mais antiga para a mais nova; a melhor resposta tem o selo *Best answer*). No fim do painel há a caixa **Reply** (para quem pode adicionar itens): a resposta é gravada com JSOM (`SP.Utilities.Utility.createNewDiscussionReply`, que liga a resposta ao tópico como o formulário do próprio quadro) e o painel e a lista são atualizados. A resposta vai para o tópico; responder a uma resposta específica, votar e marcar a melhor resposta continuam no `Flat.aspx` (botão *Open the conversation in SharePoint*), onde também aparecem as respostas a outras respostas. Em quadros grandes, indexe a coluna `ParentItemID` (filtro fora de índice acima de 5.000 itens).

**New discussion** abre um formulário no painel (assunto, mensagem, "Ask as a question"). Uma discussão é uma pasta com o tipo de conteúdo Discussion, e um item criado por REST seria uma mensagem comum; por isso a criação usa JSOM (`SP.Utilities.Utility.createNewDiscussion`, carregado de `/_layouts/15/SP.js` só quando alguém publica), em `src/common/SpRestService.ts`. A mensagem é gravada como texto escapado (sem HTML do usuário). No modo mock o tópico novo aparece na página mas não é salvo.

### Pesquisa (NSPA Search results — não é lista)

Figma `36:155`. Usa a API de pesquisa do farm (`GET /_api/search/query`, disponível no 2019/SE); nada a provisionar. Abas e filtros viram restrições KQL somadas ao texto digitado:

| Opção | KQL |
|---|---|
| Files | `IsDocument:1` |
| Sites | `contentclass:STS_Site OR contentclass:STS_Web` |
| Pages / Page | `FileExtension:aspx` |
| PDF / Word | `FileExtension:pdf` / `FileExtension:docx OR FileExtension:doc` |
| Past week / Past month | `LastModifiedTime>=<data>` |
| "Only this site" (Property Pane) | `Path:"<url do site>"` |

"Newest" ordena por `LastModifiedTime:descending`; "Relevance" usa a ordem do índice. O resumo vem de `HitHighlightedSummary`, com os termos encontrados em negrito (convertido em texto; nunca injetado como HTML). Abrir a página com `?k=<texto>` (ou `?q=`) já faz a pesquisa. No workbench local, ou com "Use sample results", mostra os 12 resultados de `search.mock.ts`.

### Global Navigation (navegação global e rodapé)

Uma lista para a intranet inteira, num site só (padrão: a raiz `/`). Lida pelo Application Customizer (`extensions/nspaGlobalChrome/NavigationService.ts`), propriedades `navigationWebUrl` (padrão `/`) e `navigationListUrl` (padrão `Lists/GlobalNavigation`).

Usa cache de 10 minutos na sessão do navegador e, se a lista não existir ou o usuário não tiver acesso, mantém os links padrão (`src/mocks/navigation.mock.ts`). **Todos os usuários precisam de leitura nessa lista.** URLs que não sejam relativas, `http(s)` ou `#` são ignoradas (proteção contra `javascript:`).

| Interno | Tipo | Observação |
|---|---|---|
| `Title` | Texto | Texto do link |
| `NspaUrl` * | Hiperlink | Destino |
| `NspaArea` * | Escolha: `Global navigation`, `Footer` | Onde aparece |
| `NspaParent` | Texto | Título do item pai (vazio = nível superior), ex.: itens de "Departments" |
| `NspaSortOrder` | Número | Ordem |

Criar: `scripts/Provision-NspaLists.ps1 -SiteUrl https://<farm> -Navigation -SampleData` (no site da navegação). O Application Customizer não tem modo de edição, por isso esta lista é criada pelo script.

### Supplier Requests (gravação)

| Interno | Tipo | Observação |
|---|---|---|
| `Title` | Texto | Título da solicitação |
| `NspaCategory` * | Texto | Recebe o rótulo do termo ou da categoria |
| `NspaReviewer` * | Pessoa | Gravado como `NspaReviewerId` |

O PeoplePicker do PnP v1 pesquisa em `_api/web/siteusers`: o revisor precisa já ser usuário do site. Sem lista selecionada, o formulário valida mas não grava (modo mock).
