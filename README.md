# NSPA Intranet — SPFx for SharePoint Server 2019 / Subscription Edition

One SPFx solution (`nspa-intranet.sppkg`) that implements the **NSPA** Figma design (file `82XLk7BHhjGx1Oxvbq2evX`) on SharePoint Server 2019 and SharePoint Server Subscription Edition (SE): 21 web parts, a global chrome (navigation, governance notice, footer) and the NSPA branding (theme, logo and modern page layout).

> The rules every change must follow are in [`CLAUDE.md`](CLAUDE.md). This README explains how the project is organised, how to run it, how to add components and how to configure and deploy them.

---

## Contents

1. [Toolchain](#1-toolchain)
2. [Getting started](#2-getting-started)
3. [Project structure](#3-project-structure)
4. [Components](#4-components)
5. [Standards (read before writing code)](#5-standards-read-before-writing-code)
6. [Creating a new component](#6-creating-a-new-component)
7. [Using the web parts](#7-using-the-web-parts)
8. [Configuration](#8-configuration)
9. [Build, versioning and packaging](#9-build-versioning-and-packaging)
10. [Deployment](#10-deployment)
11. [Troubleshooting](#11-troubleshooting)
12. [Decisions and limitations](#12-decisions-and-limitations)

---

## 1. Toolchain

SharePoint 2019 supports SPFx **1.0–1.4.1** and SE supports **1.0–1.5**. This project targets **SPFx 1.4.1** so one package runs on both. Do not upgrade any of these.

| | Version | Notes |
|---|---|---|
| Node.js | **8.17.0** | via `nvm` (nvm-windows / nvm4w). Newer Node versions do not build SPFx 1.4.1 |
| npm | 6.13.x | ships with Node 8.17 |
| Gulp CLI | `gulp-cli@2.3.0` | `npm i -g gulp-cli@2.3.0` |
| Yeoman | `yo@2.0.6` + `@microsoft/generator-sharepoint@1.10.0` | only to scaffold, optional |
| SPFx | 1.4.1 (`@microsoft/sp-*` ~1.4) | target "SharePoint 2019 onwards" |
| TypeScript | 2.4.2 | no `unknown`, no optional chaining (`?.`), no `??` |
| React | 15.6.2 | **class components only**, no hooks |
| UI | `office-ui-fabric-react` 5.131.0 | never `@fluentui/react` |
| PnP | `@pnp/spfx-controls-react` 1.20.0, `@pnp/spfx-property-controls` 1.20.0 | v1 line only (Fabric 5) |
| Styles | CSS Modules (`*.module.scss`) + `src/styles/_tokens.module.scss` | IE11-safe: no `gap` on flex |

> Editors that use a newer TypeScript (VS Code) may underline `dataVersion`, `disableReactivePropertyChanges` or class fields without an initializer. These are false positives: the build uses TS 2.4, which compiles them. `gulp bundle` is the source of truth.

## 2. Getting started

```powershell
nvm install 8.17.0
nvm use 8.17.0
npm i -g gulp-cli@2.3.0
npm ci                      # or npm install (package-lock.json is committed)
gulp trust-dev-cert         # once per machine (HTTPS certificate for localhost)
gulp serve                  # https://localhost:4321/temp/workbench.html
```

There are two workbenches:

| Workbench | URL | What works |
|---|---|---|
| Local | `https://localhost:4321/temp/workbench.html` | UI only. There is no SharePoint, so lists cannot be read: choose **Use mock data**. Extensions do not run. |
| Hosted (DEV farm) | `https://<farm>/sites/<site>/_layouts/15/workbench.aspx` (with `gulp serve` running) | Real lists, permissions and REST calls. |

To debug the application customizers on a real page, add this to `config/serve.json` (the schema requires the `default` key) and run `gulp serve`:

```json
"serveConfigurations": {
  "default": {
    "pageUrl": "https://<farm>/sites/<site>/SitePages/Home.aspx",
    "customActions": {
      "7fd95978-df55-4c2f-897b-5530b9b4c99a": { "location": "ClientSideExtension.ApplicationCustomizer", "properties": {} },
      "deed1f40-481c-4014-ac65-108325bac323": { "location": "ClientSideExtension.ApplicationCustomizer", "properties": { "modernCss": true } }
    }
  }
}
```

`gulp serve` uses a lot of memory: stop it when you are not using it.

## 3. Project structure

```
config/                       config.json (bundles + localized resources), package-solution.json, serve.json
docs/                         figma-inventory.md (Figma → SPFx map), sharepoint-lists.md (list schemas)
Pipeline/                     CI/CD examples: build the .sppkg and publish it to the App Catalog
scripts/                      Provision-NspaLists.ps1 (creates the lists from the models, PnP PowerShell 2019)
sharepoint/assets/            elements.xml / ClientSideInstance.xml (activate the two customizers)
tools/webpack/                text-loader.js, base64-loader.js (inline loaders: CSS as text, logo as base64)
src/
  styles/_tokens.module.scss  Figma tokens (colours, spacing, type) + mixins (nspa-row, nspa-stack, nspa-card, nspa-focus-ring…)
  assets/brand/               logo
  models/<list>/              one model per list: TS interface + columns + REST → model mapping (IListSchema)
  models/ListSchema.ts        the IListSchema contract and mapping helpers (urlOf, lookupTitleOf, numberOf…)
  mocks/                      sample data per list (same types as the models) + index.ts (MOCKS by list key)
  common/
    SpRestService.ts          ALL SharePoint REST/JSOM calls of the web parts
    ListProvisioner.ts        creates a list from a model ("Create list" in the setup panel)
    ListRepository.ts         reads a list through a model, or returns the mock
    NspaListWebPart.ts        base class of list-backed web parts (setup panel, list picker, loading states)
    listSourceField.ts        property pane list picker + column validation
    grid/                     NspaGridWebPart, GridService, ColumnPicker (configurable list/library grids)
    loc/                      NspaCommonStrings (shared texts)
  components/                 shared UI: ListGrid, ListSetup, DataLoader, Chart, ChartCard, Pill, ActionButton, SectionHeading,
                              SidePanel, PanelHeader, ViewTabs, SelectButton, FileTypeIcon, Icon
  extensions/
    nspaGlobalChrome/         Application Customizer: top navigation, governance notice, footer (+ NavigationService.ts)
    nspaTheme/                Application Customizer: theme + logo (once per version) + nspa-modern.css (every page)
  webparts/nspa<Name>/        one folder per web part: <Name>WebPart.ts, .manifest.json, components/, loc/, assets/
```

## 4. Components

All web parts are in the toolbox group **NSPA**.

| Component | Type | Figma | Data |
|---|---|---|---|
| **NSPA Global Chrome** | Application Customizer (Top + Bottom) | Global nav `9:999`, Governance advisory `9:328`, Footer `9:535` | *Global Navigation* list + `ClientSideComponentProperties` |
| **NSPA Theme** | Application Customizer (no UI) | Colour/type tokens, layout `9:112` / `9:122` | Composed look, logo, `nspa-modern.css` |
| **NSPA Opportunities** / **Opportunity cards** | Web part (2 presets) | ListView `9:1032`, Filters `9:896`, Card `9:1484` | *Procurement Opportunities* |
| **NSPA Featured documents** | Web part | DocumentCard `9:1025` | Document library |
| **NSPA Supplier registration progress** | Web part | ProgressStepsIndicator `9:1124` | *Supplier Registration Steps* |
| **NSPA Procurement KPIs** | Web part | ChartControl `9:1175` | *Procurement KPIs* (+ accessible table) |
| **NSPA Chart** | Web part | ChartControl `9:1175` (one card; type picked in the property pane) | Values typed in the property pane, or any list grouped by a column (count / sum / average); bars, horizontal bars, line, donut, pie (+ accessible table) |
| **NSPA World map** | Web part | WorldMap `9:1182` | *NSPA Locations* |
| **NSPA Highlights carousel** | Web part | Carousel `9:1199` | *Highlights* |
| **NSPA FAQ accordion** | Web part | AccessibleAccordion `9:1212` | *FAQ* |
| **NSPA Supplier request form** | Web part | DynamicForm `9:1226` | *Supplier Requests* |
| **NSPA Celebrations & recognition** | Web part | Celebrations `9:1291` | *Celebrations* |
| **NSPA Document library** | Web part (grid) | Document Library `9:542` + grid `9:1032` | Any library (default *Controlled Documents*) |
| **NSPA List** | Web part (grid) | grid `9:1032` (same as Document library) | Any custom, contacts or task list (default *NSPA List*); columns, sort, filters, paging and "+ New" configurable |
| **NSPA Issues log** | Web part (grid) | Issues log `9:846` + grid `9:1032` | Any list (default *Issues Log*) |
| **NSPA News & announcements** | Web part | News card `9:481` | **Site Pages**, news posts only (`PromotedState eq 2`) |
| **NSPA News archive** | Web part | News card `9:481`, Pagination `9:752` | **Site Pages**, every news post, search on title + summary |
| **NSPA Welcome tour** | Web part (home page) | — (NSPA tokens, Action buttons `9:338`) | **NSPA Tour Steps** list; who has seen it: **NSPA Tour Completions** list (one item per user) |
| **NSPA Events** | Web part | Event card `9:501` | *Events* calendar |
| **NSPA Quick links** | Web part | Quick Links `9:459` | *Quick Links* |
| **NSPA Hero** | Web part | Hero `9:384` | *Hero* |
| **NSPA Services and tools** | Web part | Services module `59:716` (Template · Branch) | **Site Pages** picked and ordered in the property pane; each card shows the page title and description |
| **NSPA In this branch** | Web part | Branch navigation `59:776` (Template · Branch) | **Site Pages** picked and ordered in the property pane; current page highlighted |
| **NSPA Branch leadership** | Web part | Branch leadership `59:828` (Template · Branch) | People picked in the property pane; name, job title and photo from the User Profile service; a photo uploaded in the property pane (saved in *Site Assets*) replaces the profile picture |
| **NSPA Contact the branch** | Web part | Branch contact `59:786` (Template · Branch) | Texts and button link typed in the property pane |
| **NSPA Discussion list** | Web part | Discussion List `36:161` | *Discussions* board |
| **NSPA Calendar** | Web part | Calendar `36:150` | *Events* calendar |
| **NSPA Announcements list** | Web part | Announcements List `36:167` | *Announcements* |
| **NSPA Search results** | Web part | Search Results `36:155` | Search REST API (`/_api/search/query`) |
| **NSPA Blazor Load** | Web part (base) | — | Any list or library; writes custom New/Edit/Display form URLs ([8.4](#84-nspa-blazor-load)) |

List columns and provisioning details: [docs/sharepoint-lists.md](docs/sharepoint-lists.md). Figma → code map: [docs/figma-inventory.md](docs/figma-inventory.md).

## 5. Standards (read before writing code)

**Figma first.** Figma is the single source of truth. Before writing UI, read the frame through the Figma MCP (`get_design_context` + screenshot), reuse the tokens of `_tokens.module.scss` and note the Figma node id in the component's doc comment (`/** Figma: News card (9:481) */`). Frames marked *Out-of-the-Box SharePoint* are references; frames marked *SPFx Custom* become web parts or customizers; the *Property Pane* frame maps to `getPropertyPaneConfiguration()`.

**Code**

- React 15 **class components** (`React.Component<IProps, IState>`); type every variable (`tslint` `typedef` rules).
- UI controls from `office-ui-fabric-react` 5.x or PnP v1. Anything PnP v1 lacks is composed with React/Fabric (see [12](#12-decisions-and-limitations)).
- All user-facing text goes in `loc/en-us.js` + `loc/mystrings.d.ts`. Texts shared by several components go in `src/common/loc` (`NspaCommonStrings`).

**SharePoint access**

- Only three files talk to SharePoint: `src/common/SpRestService.ts`, `src/common/ListProvisioner.ts` and `src/extensions/nspaGlobalChrome/NavigationService.ts`. Web parts, components and models call them; they never use `SPHttpClient`, `fetch` or JSOM directly. If you need a new call, add a method to `SpRestService`.
- Use only APIs that exist on SharePoint 2019/SE: no Graph, no Teams, no hub sites, no site designs, no modern themes.
- Reads: `Accept: application/json;odata=nometadata`. Writes: `Content-Type: application/json;odata=verbose` with `__metadata`. **`odata-version` must be `3.0`**: an empty value is rejected by 2019/SE.
- Lists over 5,000 items: filter/sort on indexed columns (`indexed: true` in the model) and page with the server continuation (`odata.nextLink`), never `$skip`.

**Styles and DOM**

- CSS Modules only (`*.module.scss`), importing `../../../styles/tokens.module`. No global CSS, no `:global`, no SharePoint class names.
- Never depend on SharePoint's DOM. **The one documented exception** is `src/extensions/nspaTheme/nspa-modern.css`: every selector starts with `html.nspa-modern`, it only handles layout (width, spacing, background, visibility), and it is rechecked after each Cumulative Update ([8.3](#83-nspa-theme)).
- IE11-safe CSS: no `gap` on flex (use the `nspa-row` / `nspa-stack` mixins), no CSS variables.

**Data**

- Every list has a **model** in `src/models/<list>/` (`IListSchema<T>`) and a **mock** in `src/mocks/`. The same model drives the REST query, the property pane validation, the "Create list" button, the docs and the provisioning script, so keep them in sync.
- A web part never shows mock data by accident: without a list it shows the setup panel (edit mode) or "not set up yet" (display mode).

## 6. Creating a new component

### 6.1 Checklist (every web part)

1. **Folder** `src/webparts/nspa<Name>/` with:
   ```
   Nspa<Name>WebPart.ts                web part class (property pane, data, render)
   Nspa<Name>WebPart.manifest.json     id (new GUID), alias, preconfiguredEntries
   components/Nspa<Name>.tsx           React class component (UI only, receives data through props)
   components/Nspa<Name>.module.scss   styles (CSS Module, tokens)
   loc/en-us.js, loc/mystrings.d.ts    strings (module 'Nspa<Name>WebPartStrings')
   assets/                             SVG/PNG exported from Figma (optional)
   ```
2. **Manifest**: generate a **new GUID** for `id` (PowerShell: `[guid]::NewGuid()`) and use the NSPA group:
   ```json
   "groupId": "5c03119e-3074-46fd-976b-c60198311f70",
   "group": { "default": "NSPA" },
   "title": { "default": "NSPA <Name>" },
   "officeFabricIconFontName": "<Fabric icon name>",
   "properties": { "listId": "" }
   ```
   Never change the `id` of a web part that is already used on pages.
3. **`config/config.json`**: add the component to the `nspa-web-parts` bundle and its strings to `localizedResources`:
   ```json
   { "entrypoint": "./lib/webparts/nspa<Name>/Nspa<Name>WebPart.js", "manifest": "./src/webparts/nspa<Name>/Nspa<Name>WebPart.manifest.json" }
   "Nspa<Name>WebPartStrings": "lib/webparts/nspa<Name>/loc/{locale}.js"
   ```
4. **Build** with `gulp bundle` (it must finish without errors) and test in the local and hosted workbenches.
5. **Document** it in the table of [section 4](#4-components) (and in `docs/` if it uses a list).

### 6.2 Simple web part (no list)

Extend `BaseClientSideWebPart` and render the component. Examples: `src/webparts/nspaBlazorLoad`, `src/webparts/nspaSearchResults`.

```ts
export default class NspaFooWebPart extends BaseClientSideWebPart<INspaFooWebPartProps> {
  public render(): void {
    const element: React.ReactElement<INspaFooProps> = React.createElement(NspaFoo, { title: this.properties.title });
    ReactDom.render(element, this.domElement);
  }
  protected onDispose(): void { ReactDom.unmountComponentAtNode(this.domElement); }
  protected get dataVersion(): Version { return Version.parse('1.0'); }
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration { /* … */ }
}
```

If a property change triggers a SharePoint write (or an expensive reload), make the pane non-reactive (`disableReactivePropertyChanges` returns `true`) and act in `onAfterPropertyPaneChangesApplied()`, so it runs once on **Apply** instead of once per keystroke.

### 6.3 List-backed web part (the standard)

1. **Model** — `src/models/<list>/<Item>.ts`:
   ```ts
   export interface IFoo { title: string; url: string; }
   const F = { url: 'NspaUrl', order: 'NspaSortOrder' };   // internal names, prefixed with Nspa
   export const FOO_LIST: IListSchema<IFoo> = {
     key: 'foo',                       // also the mock key
     title: 'Foo', url: 'Lists/Foo',   // suggested when the list is created
     baseTemplate: 100,                // 100 list, 101 library, 106 events, 108 discussions, 119 Site Pages
     fields: [
       { name: F.url, displayName: 'URL', type: 'URL', required: true },
       { name: F.order, displayName: 'Order', type: 'Number', indexed: true }
     ],
     requiredFields: [F.url],          // a list without them is rejected in the property pane
     select: ['Title', F.url], orderBy: `${F.order} asc`,
     fromItem: (row: any): IFoo => ({ title: row.Title || '', url: urlOf(row[F.url]) || '#' })
   };
   ```
2. **Mock** — `src/mocks/foo.mock.ts` (data taken from Figma), registered in `src/mocks/index.ts` under the same key (`foo: fooMock`).
3. **Web part** — extend `NspaListWebPart<IProps, IFoo>`. It provides the setup panel (*Use this list / Create list / Use mock data*), the list picker with column validation, loading/error/empty states and the mock fallback:
   ```ts
   export default class NspaFooWebPart extends NspaListWebPart<INspaFooWebPartProps, IFoo> {
     protected get schema(): IListSchema<IFoo> { return FOO_LIST; }
     protected queryOptions(): IQueryOptions { return { top: this.properties.count || 8 }; }
     protected get queryProperties(): string[] { return ['count']; }   // properties that change the query
     protected renderContent(): void {
       this.renderWithItems((items: IFoo[]) => React.createElement(NspaFoo, { items }));
     }
     protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
       // groupFields: [...this.listSourceFields(strings.ListLabel), …]
     }
   }
   ```
   Full example: `src/webparts/nspaQuickLinks`.
4. **Provisioning and docs** — add the list to `scripts/Provision-NspaLists.ps1` and `docs/sharepoint-lists.md` with the same internal names, types and indexes as the model.

### 6.4 Grid web part (any list or library, configurable columns)

Extend `NspaGridWebPart` (`src/common/grid`) and implement `isLibrary`, `defaultViewFields` and `gridMock()`. Optional: `renderHeading()`, `initialFilters(fields)` (return `undefined` for none) and `initialFiltersKey`. The editor then picks the columns, their order, the sort, the page size and the filter bar/pane in the property pane. Examples: `nspaDocumentLibrary` (libraries), `nspaListGrid` (any list, the simplest one to copy), `nspaIssuesLog` (list with a heading and initial filters).

The list picker offers the base template of the schema; a schema can offer several with `pickerTemplates` (an OData filter of the PnP picker, `src/common/listPickerFilter.ts`). *NSPA List* offers custom lists (100), datasheet lists (120), contacts (105) and tasks (107, and 171 = the *Tasks* app of SharePoint 2013+); *Create list* still creates a custom list. Task *% Complete* (Number with `Percentage="TRUE"`) is shown as `50%`, *Related Items* is not offered as a column.

### 6.5 Application Customizer

An extension gets its own bundle in `config/config.json` and is activated by a `CustomAction` in `sharepoint/assets/elements.xml` (and `ClientSideInstance.xml`). To reach subsites too, call `syncSiteCustomizer` and `claimCustomizer` from `src/common/siteCustomizer.ts` in `onInit` (see the two NSPA customizers). Render only into the `Top`/`Bottom` placeholders (`this.context.placeholderProvider`). When you change `elements.xml`, bump the feature `version` in `config/package-solution.json`, otherwise existing sites keep the old custom actions.

## 7. Using the web parts

1. Edit a modern page → **+** → group **NSPA** → pick the web part.
2. A list-backed web part opens the **Data source** setup panel:
   - **Use this list**: the expected list (model `url`) already exists in the site;
   - **Create list**: creates it with all the columns (needs *Manage Lists*);
   - **Use mock data**: sample data from Figma, for demos and tests.
3. Open the web part settings (pencil) to change the list, the number of items, the columns, the texts, etc. Picking a list replaces the mock data; a list without the required columns is rejected and the missing columns are listed.
4. In display mode, a web part that was never set up shows "This web part has not been set up yet" (never mock data).

To create all lists at once (with sample data):

```powershell
.\scripts\Provision-NspaLists.ps1 -SiteUrl https://<farm>/sites/<site> -SampleData
.\scripts\Provision-NspaLists.ps1 -SiteUrl https://<farm> -Navigation -SampleData   # Global Navigation list, root site
```

**News:** *NSPA News & announcements* reads the site's **Site Pages** library and shows only pages published as **news posts**, newest first (`FirstPublishedDate`), with the page banner image. *NSPA News archive* lists **every** news post of the same library, with a search box and pages: all posts are read once (server pages of 500, up to 5,000) and filtered in the browser on the **title and the summary** (page *Description*, a multi-line field that SharePoint REST cannot filter); every word must match, case and accents ignored. The page body is not searched (that would need SharePoint Search and its crawl).

**Welcome tour:** add *NSPA Welcome tour* to the home page only. It opens a dialog with the steps of the **NSPA Tour Steps** list (Title, Text, optional Image whose description is the alt text, Order) **by itself once per user**, in view mode only (editors get a placeholder with *Preview*, which records nothing). Finish, *Skip tour*, × and Esc all count as seen.
- "Seen" is recorded in the **NSPA Tour Completions** list of the same site (`Lists/NspaTourCompletions`, one item per user and tour version, Title = `tour-v<version>`, filtered on `AuthorId`) and cached in the browser (`localStorage`), so the list is read only until the tour was seen in that browser. Without the list the browser cache alone is used (the tour then shows again in another browser).
- The property pane shows whether the completions list exists and, for site owners, a **Create** button: it creates the list with **item-level permissions** (users read and edit only their own items) and **Contribute for the site visitors** (own permissions). Steps it cannot do are listed to finish by hand. `scripts/Provision-NspaLists.ps1` creates both lists the same way.
- To show the tour again to everyone after changing the steps, change **Tour version** (e.g. `1` → `2`).
- *Take the intranet tour* (optional button on the page) opens it again at any time.

## 8. Configuration

### 8.1 Web part properties

Each web part is configured in its property pane; the defaults are in `preconfiguredEntries[0].properties` of its manifest.

### 8.2 NSPA Global Chrome

`ClientSideComponentProperties` of the *NSPA Global Chrome* custom action (`sharepoint/assets/elements.xml`, or per site with PnP PowerShell). Every key is optional; missing keys fall back to the Figma defaults in `src/extensions/nspaGlobalChrome/IGlobalChromeConfig.ts`.

| Property | Default | Purpose |
|---|---|---|
| `navigationWebUrl` | — | Server-relative URL of the site with the *Global Navigation* list. Empty: the root of the current site collection (e.g. `/sites/NSPAModern`), then the root site `/` |
| `navigationListUrl` | `Lists/GlobalNavigation` | Web-relative URL of that list |
| `networkLabel`, `homeUrl` | `NSPA NETWORK`, `/` | Brand label and its link |
| `links` | sample navigation | Fallback links while the list does not exist |
| `advisory` | Governance notice | `{ enabled, label, message, linkText, mobileLinkText, url }` |
| `search` | enabled, "Search the intranet" | `{ enabled, placeholder, resultsUrl }`: search box (Figma Search Box `9:206`) drawn in the row of the SharePoint header, right-aligned (`HeaderLayer.tsx`: SPFx cannot render inside the header, so the layer sits in the Top placeholder, is moved down over the header and follows its scroll). Enter goes to `resultsUrl` with `?k=<text>`: set it to a page with the **NSPA Search results** web part; empty = SharePoint's results page of the site collection (`/_layouts/15/osssearchresults.aspx`) |
| `menu` | enabled, root of the site collection | `{ enabled, webUrl }`: site menu under the header (Figma Mega menu `9:317`) built from the **SharePoint global navigation of the root site of the site collection** (*Site settings > Navigation > Global Navigation*, structural or managed/term store), so every subsite shows the same menu; `webUrl` only to use another site. Read with `/_api/navigation/MenuState?mapprovidername='GlobalNavigationSwitchableProvider'` (what SharePoint shows, subsites and pages included); when that cannot be read, the top link bar (`/_api/web/Navigation/TopNavigationBar`). First level = categories of the bar, second level = links of each column; a node without URL is a heading; hidden nodes are left out. Cached 10 minutes per session. While there is a menu, the chrome sets `html.nspa-has-menu`: `nspa-modern.css` moves the command bar (`.commandBarWrapper`) 42 px down to make room for it and hides the header's own navigation. Local workbench: `src/mocks/topNavigation.mock.ts` |
| `footer` | NSPA footer | `{ organisation, location, office, links, note }` |

The global links and footer links are managed in the **Global Navigation** list, on the root of the site collection (or the root site `/`, or `navigationWebUrl`); the customizer caches them in the browser for 10 minutes. When the list is not found, the configured / sample links are shown and the browser console says where it looked (`[NspaGlobalChromeApplicationCustomizer] Global Navigation list not found in …`).

**Site notices (e.g. planned maintenance):** add an item to the **NSPA Site Notices** list, in the same site as the Global Navigation list (`Lists/NspaSiteNotices`; `scripts/Provision-NspaLists.ps1 -Navigation` creates both). The NSPA Global Chrome shows it in a band at the very top of **every modern page**, above the NSPA Network bar:
- **Title** = the message (e.g. *SharePoint will be unavailable on Saturday 20 December from 08:00 to 12:00.*); **Type** = Critical (red), Warning or Maintenance (amber), Information (blue), written before the message so color is not the only cue;
- **Show from / Show until** (date and time, both optional): the notice shows only in that window, so it can be prepared in advance and disappears by itself;
- **More information** (optional link; its description is the link text); **Users can close it**: users may hide it with ×, remembered in their browser until the item is edited. Critical notices cannot be closed.
- At most 3 notices at once, most severe first (`notices.max`). The list is read at most every 2 minutes per browser tab and again every 5 minutes while a page stays open. No list, or no active item: nothing is shown. To turn the feature off: `"notices": { "enabled": false }` in the customizer properties.

### 8.3 NSPA Theme

Properties of the *NSPA Theme* custom action:

| Property | Default | Purpose |
|---|---|---|
| `bodyFont` / `headingFont` | `Segoe UI` / `Segoe UI Semibold` | Fonts of the composed look (`nspa.spfont`) |
| `fontWoffUrl` | — | `.woff` published on the farm, to use e.g. Inter |
| `cascadeToSubsites` | `true` | From the site collection root, also brand every subsite |
| `applyLogo` | `true` | Upload `nspa-logo.png` and set it as the site logo |
| `modernCss` | `true` | Inject `nspa-modern.css` on every modern page |
| `hideSiteNav` | `true` | Hide the left site navigation (the Global Chrome replaces it) |
| `siteSubtitle` | `NATO Support and Procurement Agency` | Line under the site title when the site has no description (`""` = no line) |
| `themeVersion` | — | Set any value to re-apply the theme without a new package |

**Theme and logo (once per version).** `nspa.spcolor`, `nspa.spfont` and `nspa-logo.png` are uploaded to `/_catalogs/theme/15`, applied with `SP.Web.ApplyTheme`, and the site logo is set. The applied version is stored in the web property bag (`NspaThemeVersion`) and compared with the package version, so it runs once per site and per release. Only users with *Apply Themes and Borders* (owners/designers) apply it; visitors only read the stamp. Every new package version re-applies the theme and overwrites manual "Change the look" changes. Colours live in `NspaThemeDefinition.ts`, which mirrors `_tokens.module.scss`: change both together.

**Modern layout (`nspa-modern.css`, every page).** Content centred in a 1280 px column (80 px gutters at 1440 px, 32 px on medium screens, 20 px on mobile), page background `#F1F5FA`, white header aligned to the column (54×46 logo, title and subtitle as in Figma `9:199`; the subtitle is the **site description** from *Site information*, set by the customizer as the CSS variable `--nspa-site-subtitle`, else `siteSubtitle`), alternating section bands (odd/even `CanvasZoneContainer`), left navigation hidden.

**After every Cumulative Update**, check a communication site page, a team site page and a library:
1. the left navigation is hidden and the content uses the full width;
2. sections are centred at 1280 px and aligned with the header logo;
3. full-width sections still go edge to edge;
4. edit mode: the toolbar and the property pane still work.
5. a list configured by NSPA Blazor Load (modern view): SharePoint's **New** and **Edit** are hidden and **New item** / **Edit item** / **Open** are shown; another list still shows SharePoint's buttons.

If something breaks, set `modernCss: false`, then fix the selectors (F12 → inspect).

### 8.4 NSPA Blazor Load

Base web part that will host Blazor components (for now it renders a placeholder, `components/NspaBlazorLoad.tsx`). Its property pane connects a list or library to external forms:

| Property | Purpose |
|---|---|
| `listId` | List or document library (any template) |
| `newUrl` | Written to `NewFormUrl` of every content type of the list |
| `editUrl` | Written to `EditFormUrl` |
| `displayUrl` | Written to `DisplayFormUrl` |

- The URLs are written when you click **Apply** in the property pane, if a list is selected and at least one URL is filled in. An empty field leaves that form unchanged. Folder content types are skipped. The result ("List forms updated (n content types)" or the error) is shown in the pane.
- Requires *Manage Lists* on the site.
- SharePoint appends `?List={id}&ID={n}&Source=…` (and `ContentTypeId`) to the URL: the Blazor app reads them to load the item and to return to the list.
- **Modern list experience:** it ignores the content type form URLs. On **Apply** the web part also registers the **NSPA List Forms** Command Set (`src/extensions/nspaListForms`) on the selected list only (list `UserCustomAction`, nothing in `elements.xml`). It reads the URLs from the list's content types (the same ones the classic experience uses) and adds **New**, **Edit** and **Open** buttons (Edit/Open with one item selected) that go to them with the `ListId` (list GUID), `ItemId` and `Source` parameters. Lists without custom URLs are not touched. The button icons are PNGs in `src/extensions/nspaListForms/assets`, copied by `gulpfile.js` to `temp/deploy` (ClientSideAssets in the .sppkg) because SPFx 1.4.1 resolves `iconImageUrl` against the CDN path.
- On those lists the Command Set adds `nspa-forms-new` / `nspa-forms-edit` to `<html>` (only for the URLs filled in) and `nspa-modern.css` (section 6b, the documented exception) hides SharePoint's own **New** / **Edit** buttons, matched by their English `aria-label`. The item link and the item's "…" menu still open SharePoint's own forms.
- Document libraries: **New** creates a document from the template and does not use `newUrl`; Edit/Display properties use the custom URLs.
- The NSPA grids (NSPA List grid, Document library, Issues log) read the same content type URLs (`src/common/listForms.ts`, shared with the Command Set): **+ New**, the item link / **Open details**, **Edit item** and the library **Properties** open the custom forms with `ListId`, `ItemId` and `Source` when they are set, and SharePoint's own forms otherwise.
- Check on your farm that absolute URLs (`https://…`) are honoured by both the classic and the modern list experience; if not, point the forms to a redirect page inside the site.

## 9. Build, versioning and packaging

```powershell
gulp bundle                    # dev build (no version change)
gulp bundle --ship             # production build: bumps the solution version
gulp package-solution --ship   # sharepoint/solution/nspa-intranet.sppkg
gulp test                      # unit tests (mocha + chai, src/**/tests/*.test.ts)
```

- **Unit tests.** `src/common/tests/listForms.test.ts` covers the Blazor form rules shared by the List Forms Command Set and the grids (`src/common/listForms.ts`): which content type URL is used (folders skipped, first item content type, blanks), how the target URL is built (server-relative, web-relative, `~site/`, absolute, existing query string, `ListId`, `ItemId`, `Source`) and the fallback to SharePoint's own forms. Keep the tested logic free of React, SCSS and SPFx context so it runs in the test bundle.

- **Automatic version.** Every `gulp bundle --ship` (or `--production`) increments the last number of `solution.version` in `config/package-solution.json` (e.g. `1.0.0.6` → `1.0.0.7`) before webpack runs, and the following `package-solution --ship` packages that same version. The version is also injected into the bundle (`__NSPA_SOLUTION_VERSION__`) and used by NSPA Theme. **Commit `package-solution.json` after each release build.**
- `includeClientSideAssets: true`: the JS/CSS/images go inside the `.sppkg` and are served from the App Catalog (no CDN needed).
- The logo and `nspa-modern.css` are inlined into the bundle by the loaders in `tools/webpack/`.

## 10. Deployment

### Manual

1. Upload `sharepoint/solution/nspa-intranet.sppkg` to the farm **App Catalog** (*Apps for SharePoint*), check **Make this solution available to all sites in the organization** and click **Deploy**. `skipFeatureDeployment` is `true`: the **web parts** are available in every site and subsite without adding the app there.
2. On the **root site of each site collection**: *Site contents* → **New → App** → the NSPA app (or **Upgrade** for a new version). The app's feature activates the two customizers on that site, and the first visit of a site owner (*Manage Web*) on the root site registers them for the whole site collection (`src/common/siteCustomizer.ts`): every subsite, including the ones created later, gets the NSPA layout, navigation and footer without adding the app. Property changes in a new package are copied the same way.
   - Adding the app to a subsite is not needed (it still works: each customizer runs once per page).
   - **Removing** the app from the root site: the next visit of a site owner on the root site removes the site collection registration.
   - If the registration is refused (some farms only allow it to Site Collection Administrators), the browser console says so (`[NspaSiteCustomizer]`): open the root site once as a Site Collection Administrator.
3. (Optional) Run `scripts/Provision-NspaLists.ps1` and pick the lists in the web parts.
4. Adjust the Global Chrome and Theme properties if needed ([8.2](#82-nspa-global-chrome), [8.3](#83-nspa-theme)).

### Pipeline

[`Pipeline/`](Pipeline/README.md) contains examples to adapt (GitHub Actions and Azure DevOps Server) that build the package with Node 8.17 and publish it to the App Catalog with PnP PowerShell 2019, plus `Deploy-NspaPackage.ps1`, which can also be run by hand.

## 11. Troubleshooting

| Symptom | Cause / fix |
|---|---|
| `The header OData-Version must be 3.0 or 4.0` | A request with an empty `odata-version` header. Always send `'3.0'` (see `SpRestService`). |
| `The field or property 'ItemChildCount' does not exist` | Not available through REST on 2019/SE: use `Folder/ItemCount` with `$expand=Folder`. |
| A web part shows "Sample data" | No list selected: pick one in the property pane (*Data source*). |
| Theme not applied | The user needs *Apply Themes and Borders*. Check the console (`[NspaTheme]`) and the `NspaThemeVersion` property bag value; set `themeVersion` to force a re-apply. |
| Layout broken after a CU | Set `modernCss: false`, then update the selectors of `nspa-modern.css`. |
| `gulp serve` killed or very slow | Low memory: close other apps and run it only when needed. |
| Red squiggles in VS Code | Newer TypeScript in the editor; trust `gulp bundle` (TS 2.4). |

## 12. Decisions and limitations

- **PnP v1 (1.20.0).** `ListView`, `ChartControl`, `PropertyFieldListPicker` and `PropertyFieldMultiSelect`/`PropertyFieldOrder` come from PnP. DynamicForm, LivePersona, ProgressStepsIndicator, ColumnPicker and BrandFontPicker do not exist in v1 and are composed with React/Fabric. The PnP `Map` is a single-point OpenStreetMap/Bing iframe (needs internet), so the world map is custom. The PnP `Pagination` uses `$skip`, which lists do not support, so paging uses the server continuation.
- **Global navigation** is simulated by the customizer (no hub sites on 2019).
- **Footer** uses the `Bottom` placeholder (no native footer on 2019 modern pages).
- **Out-of-the-box frames** (Document library, Issues log, News, Events, Quick links, Hero) were built in SPFx on purpose: the 2019/SE native web parts cannot take the NSPA look.
- **Sample images** were exported from Figma and reduced to 2× their display size (JPEG) to keep the package small.
- **Fonts:** Inter if installed, otherwise Segoe UI; no fonts are loaded from a CDN.
- **Sample data** comes from Figma and is not real procurement data.
- **Known debt:** `NspaRequestForm` still calls SharePoint directly from its component; move that call to `SpRestService` when the component is next changed.
