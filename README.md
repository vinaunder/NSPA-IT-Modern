# NSPA Intranet — SPFx para SharePoint Server 2019 / SE

Implementação do design Figma **NSPA** (`82XLk7BHhjGx1Oxvbq2evX`) como solução SPFx única (`nspa-intranet.sppkg`).

| | |
|---|---|
| SPFx | 1.4.1 (alvo "SharePoint 2019 onwards") |
| Node | 8.17.0 (via nvm-windows) |
| React / TypeScript | 15.6.2 / 2.4.2 — somente Class Components |
| UI | `office-ui-fabric-react` 5.131.0, `@pnp/spfx-controls-react` 1.20.0, `@pnp/spfx-property-controls` 1.20.0 (última linha v1, Fabric 5.x) |
| Estilos | CSS Modules + tokens Figma em `src/styles/_tokens.module.scss` (sem `gap` em flex: compatível com IE11) |

## Componentes

| Componente | Tipo | Figma | Dados |
|---|---|---|---|
| **NSPA Global Chrome** | Application Customizer (Top + Bottom) | Global nav `9:999`, Governance advisory `9:328`, Footer `9:535` | `ClientSideComponentProperties` (padrões do Figma) |
| **NSPA Opportunities** / **Opportunity cards** | Web Part (2 presets) | ListView `9:1032`, Filters Pane `9:896`, Opportunity card `9:1484`, Property Pane `9:1378` | Lista *Procurement Opportunities* |
| **NSPA Featured documents** | Web Part | DocumentCard `9:1025` | Biblioteca de documentos |
| **NSPA Supplier registration progress** | Web Part | ProgressStepsIndicator `9:1124` | Lista *Supplier Registration Steps* |
| **NSPA Procurement KPIs** | Web Part | ChartControl `9:1175` (PnP `ChartControl`) | Lista *Procurement KPIs* (+ tabela acessível) |
| **NSPA World map** | Web Part | WorldMap `9:1182` | Lista *NSPA Locations* (mapa Natural Earth) |
| **NSPA Highlights carousel** | Web Part | Carousel `9:1199` | Lista *Highlights* |
| **NSPA FAQ accordion** | Web Part | AccessibleAccordion `9:1212` | Lista *FAQ* |
| **NSPA Supplier request form** | Web Part | DynamicForm `9:1226` | Lista *Supplier Requests* |
| **NSPA Celebrations & recognition** | Web Part | Celebrations `9:1291` | Lista *Celebrations* |
| **NSPA Document library** | Web Part | Document Library `9:542` + grid `9:1032` | Qualquer biblioteca (padrão *Controlled Documents*); colunas, ordenação, filtros, paginação e upload configuráveis |
| **NSPA Issues log** | Web Part | Issues log `9:846` + grid `9:1032` | Qualquer lista (padrão *Issues Log*); colunas, ordenação, filtros, paginação e "+ New" configuráveis |
| **NSPA News & announcements** | Web Part | News card `9:481` (Newsroom `9:118`) | Lista *Announcements* |
| **NSPA Events** | Web Part | Event card `9:501` | Calendário *Events* |
| **NSPA Quick links** | Web Part | Quick Links `9:459` | Lista *Quick Links* |
| **NSPA Hero** | Web Part | Hero `9:384` | Lista *Hero* |
| **NSPA Discussion list** | Web Part | Discussion List `36:161` | Quadro de discussão *Discussions* |
| **NSPA Calendar** | Web Part | Calendar `36:150` | Calendário *Events* (mesma lista de NSPA Events) |
| **NSPA Announcements list** | Web Part | Announcements List `36:167` | Lista *Announcements* (mesma de NSPA News) |
| **NSPA Search results** | Web Part | SharePoint Search Results `36:155` | API de pesquisa do SharePoint (`/_api/search/query`) |

Os seis de Document library a Hero estão na seção "Out-of-the-Box SharePoint" do Figma, mas foram feitos em SPFx a pedido: no 2019/SE as Web Parts nativas não aceitam o visual NSPA.

## Dados: models, mocks e listas

Toda Web Part tem no Property Pane o grupo **Data source**, com o seletor da lista de onde vêm os dados.

- `src/models/<lista>/` — um modelo por lista: interface TypeScript, colunas (nomes internos, tipo, obrigatória, índice) e o mapeamento REST → modelo.
- `src/mocks/` — dados de teste por lista, com os mesmos tipos. Usados quando nenhuma lista está selecionada (aviso "Sample data" na Web Part).
- `src/common/ListRepository.ts` — lê a lista pelo modelo, ou devolve o mock.
- `src/common/NspaListWebPart.ts` — base das Web Parts: ao adicionar a Web Part, painel com **Create list / Use this list / Use mock data**; seletor de lista com validação; estados de loading/erro/vazio.
- `scripts/Provision-NspaLists.ps1 -SiteUrl <site> -SampleData` — cria as listas iguais aos modelos e carrega os dados dos mocks.

Detalhes e colunas: [docs/sharepoint-lists.md](docs/sharepoint-lists.md). Mapeamento Figma: [docs/figma-inventory.md](docs/figma-inventory.md).

## Estrutura

```
config/                 config.json (2 bundles), package-solution.json, serve.json, tslint.json
docs/                   inventário Figma → SPFx, esquemas de listas
scripts/                Provision-NspaLists.ps1 (PnP PowerShell 2019)
sharepoint/assets/      elements.xml / ClientSideInstance.xml (customizer)
src/
  styles/_tokens.module.scss   tokens Figma + mixins (row/stack/card/focus)
  models/<lista>/              modelo por lista (interface + colunas + mapeamento)
  mocks/                       dados de teste por lista (+ assets/ com imagens de exemplo)
  common/                      SpRestService, ListRepository, NspaListWebPart, listSourceField, format
  components/                  Pill/StatusBadge, ActionButton, SectionHeading, DataLoader, ListSetup, FileTypeIcon, PanelHeader, ViewTabs, SelectButton, Icon
  extensions/nspaGlobalChrome/ Application Customizer
  webparts/nspa*/              19 Web Parts (cada uma com components/, loc/, assets/)
```

## Comandos

```powershell
nvm use 8.17.0
npm install
gulp trust-dev-cert           # uma vez por máquina (certificado HTTPS de localhost)
gulp serve                    # workbench local (https://localhost:4321/temp/workbench.html)
gulp bundle --ship
gulp package-solution --ship  # sharepoint/solution/nspa-intranet.sppkg
```

**Workbench local (sem SharePoint):** as Web Parts abrem no painel "Data source"; a busca da lista falha (não há SharePoint) — use **Use mock data**. O Application Customizer não roda no workbench.

**Testar o customizer num farm:** em `config/serve.json`, adicione (o schema exige a chave `default`):

```json
"serveConfigurations": {
  "default": {
    "pageUrl": "https://<farm>/sites/<site>/SitePages/Home.aspx",
    "customActions": {
      "7fd95978-df55-4c2f-897b-5530b9b4c99a": { "location": "ClientSideExtension.ApplicationCustomizer", "properties": {} }
    }
  }
}
```

## Implantação (2019 / SE)

1. Envie `nspa-intranet.sppkg` ao **App Catalog** do farm (`includeClientSideAssets: true` — os assets vão junto no pacote).
2. Adicione o app nos sites. O customizer é ativado pela feature (`elements.xml`) em cada site onde o app for instalado.
3. (Opcional) Rode `scripts/Provision-NspaLists.ps1 -SiteUrl <site>` e selecione as listas nas Web Parts.
4. Ajuste links da navegação, aviso de governança e rodapé via `ClientSideComponentProperties` (formato em `src/extensions/nspaGlobalChrome/IGlobalChromeConfig.ts`).

## Branding NSPA: tema, master page e logo (aplicado uma vez por versão)

O Application Customizer **NSPA Theme** (`src/extensions/nspaTheme`) aplica a identidade NSPA de uma vez. Ele vai na mesma feature do Global Chrome e não desenha nada na página.

- **Tema** (*composed look*, o recurso de tema do 2019/SE): paleta `nspa.spcolor` (cores dos tokens do Figma) e esquema de fontes `nspa.spfont`, em `/_catalogs/theme/15`.
- **Master page** (páginas clássicas): `NspaMinimal.master`, `nspa-masterpage.css` e `nspa-navigation.js` de `sharepoint/masterpage`, com `{{SiteUrl}}` trocado pelo site collection, enviados para `/_catalogs/masterpage/nspa`, com check-in de versão principal e aprovação quando a galeria exige. Depois vira `MasterUrl` e `CustomMasterUrl` de cada site. Desligue com `applyMasterPage: false`.
- **Logo:** `src/assets/brand/nspa-logo.png` vai para a mesma pasta e vira o `SiteLogoUrl` de cada site. Desligue com `applyLogo: false`.
- Os arquivos entram no bundle pelos loaders de `tools/webpack` (cerca de 50 KB, em cache no navegador); as fontes continuam em `sharepoint/masterpage` e `src/assets/brand`. `scripts/Deploy-NspaMasterPage.ps1` continua servindo para publicar ou reverter (`-Revert` volta para `seattle.master`) manualmente.

- **Controle de versão:** a versão aplicada fica no property bag de cada site (`NspaThemeVersion`). No carregamento, o customizer compara com a versão do pacote (`config/package-solution.json` → `solution.version`, injetada no build pelo `gulpfile.js`). Se for igual, não faz nada; depois da primeira confirmação, o navegador guarda o resultado e nem consulta mais o SharePoint.
- **Quem aplica:** somente um usuário com permissão *Apply Theme and Border* (proprietário/designer). Visitantes só leem o carimbo (uma vez por sessão).
- **O que faz:** grava `nspa.spcolor` e `nspa.spfont` em `/_catalogs/theme/15` do site collection, chama `SP.Web.ApplyTheme` e grava o carimbo. **Na raiz do site collection, aplica também em todos os subsites** (recursivo). Subsites criados depois são tematizados na primeira visita de um proprietário.
- **Versão automática:** todo `gulp bundle --ship` (ou `--production`) incrementa o último número de `solution.version` em `config/package-solution.json` (ex.: `1.0.0.4` → `1.0.0.5`) antes do webpack, e o `gulp package-solution --ship` seguinte empacota essa mesma versão. Builds sem `--ship` e o `gulp serve` não mudam a versão. Faça commit do `package-solution.json` junto com cada release.
- **Reaplicar:** cada build `--ship` gera versão nova, então o tema é reaplicado no próximo deploy (ou defina `themeVersion` nas propriedades para reaplicar sem pacote novo). Atenção: toda versão nova do pacote reaplica o tema e sobrescreve alterações manuais de "Change the look".
- **Fontes:** padrão `Segoe UI` / `Segoe UI Semibold` (o fallback de `$nspa-font-family`). Para usar Inter, publique o `.woff` no farm e defina `bodyFont`, `headingFont` = `Inter` e `fontWoffUrl` nas propriedades (`sharepoint/assets/elements.xml`).
- Cores: `NspaThemeDefinition.ts` espelha `_tokens.module.scss`; altere os dois juntos.

## Master page (páginas clássicas)

Páginas **modernas** ignoram master pages — nelas o cabeçalho/rodapé vêm do Application Customizer. Para sites/páginas **clássicas** há `sharepoint/masterpage/NspaMinimal.master` (+ `nspa-masterpage.css`), com o mesmo layout do Figma: navegação global, aviso de governança, cabeçalho (logo, título, busca), quick launch e rodapé. Suite bar, ribbon e todos os `ContentPlaceHolder` nativos são preservados.

```powershell
.\scripts\Deploy-NspaMasterPage.ps1 -SiteUrl https://<farm>/sites/<site>          # só envia
.\scripts\Deploy-NspaMasterPage.ps1 -SiteUrl https://<farm>/sites/<site> -Apply   # envia e aplica
.\scripts\Deploy-NspaMasterPage.ps1 -SiteUrl https://<farm>/sites/<site> -Revert  # volta para seattle.master
```

Os links da navegação e do rodapé vêm da lista **Global Navigation** (mesma lista do Application Customizer), lida por `nspa-navigation.js`; os links escritos no `.master` são só o fallback. Ver [docs/sharepoint-lists.md](docs/sharepoint-lists.md#global-navigation-navegação-global-e-rodapé).

## Decisões e limitações

- **PnP v1 (1.20.0):** `ListView`, `ChartControl` e `PropertyFieldMultiSelect`/`PropertyFieldOrder` (seletor de colunas dos grids) vêm do PnP. DynamicForm, LivePersona, ProgressStepsIndicator, ColumnPicker e BrandFontPicker não existem na linha v1 — foram compostos em React/Fabric. O `Map` do PnP é um iframe do OpenStreetMap/Bing com um único ponto (exige internet) e não substitui o mapa da OTAN; o `Pagination` do PnP numera páginas com `$skip`, que listas não suportam, por isso a paginação usa a continuação do servidor.
- **Navegação global:** sem Hub Sites no 2019, a navegação é simulada pelo customizer.
- **Rodapé:** sem rodapé nativo nas páginas modernas do 2019, ele usa o placeholder `Bottom`.
- **Imagens de exemplo:** exportadas do Figma e reduzidas para 2× o tamanho exibido (JPEG) para o pacote ficar leve.
- **Fonte Inter:** usada se instalada; caso contrário, Segoe UI (sem carregar fontes de CDN).
- **Dados ilustrativos:** todos os registros de exemplo vêm do Figma e não são dados reais de aquisição.
