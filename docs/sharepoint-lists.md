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

**Por script:** `scripts/Provision-NspaLists.ps1 -SiteUrl <site> [-SampleData]` cria as 8 listas exatamente como nos modelos (útil para vários sites de uma vez) e, com `-SampleData`, carrega os dados dos mocks.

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
| `NspaChartType` * | Escolha: `Bars`, `Line`, `Donut` | |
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

### Global Navigation (navegação global e rodapé)

Uma lista para a intranet inteira, num site só (padrão: a raiz `/`). Lida por:
- **páginas modernas** → Application Customizer (`extensions/nspaGlobalChrome/NavigationService.ts`), propriedades `navigationWebUrl` (padrão `/`) e `navigationListUrl` (padrão `Lists/GlobalNavigation`);
- **páginas clássicas** → `sharepoint/masterpage/nspa-navigation.js`, carregado pela `NspaMinimal.master`, que preenche `#nspaNavList` e `#nspaFooterLinks` (atributos `data-nav-web` / `data-nav-list` no `<nav id="nspaGlobalNav">`).

Os dois usam cache de 10 minutos na sessão do navegador (mesma chave) e, se a lista não existir ou o usuário não tiver acesso, mantêm os links padrão (`src/mocks/navigation.mock.ts` / HTML da master page). **Todos os usuários precisam de leitura nessa lista.** URLs que não sejam relativas, `http(s)` ou `#` são ignoradas (proteção contra `javascript:`).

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
