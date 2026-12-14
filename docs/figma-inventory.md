# NSPA — Figma inventory → SPFx implementation

Figma file: `82XLk7BHhjGx1Oxvbq2evX` (NSPA). Target: SharePoint Server 2019 / SE, SPFx 1.4.1, React 15, TypeScript 2.4, Office UI Fabric React 5.x, PnP v1.

## Pages

| Page | Node | Role |
|---|---|---|
| NSPA 01 · Design System | `9:104` | Tokens + component library (source of truth) |
| NSPA 02 · Intranet Home (1440) | `9:112` | Communication Site composition |
| NSPA 03 · Procurement & Operations (1440) | `9:122` | Modern Team Site composition |
| NSPA 04 · Mobile Home (390) | `9:127` | Responsive reference |

## Tokens

Figma Variables `nspa/*` → `src/styles/_tokens.module.scss`. Note: in the identity legend the **Secondary** swatch renders black in Figma, while the variable value is `#102B49`. We use the variable value; ask design to check the binding.

## Out-of-the-Box SharePoint (visual reference only — do not rebuild)

These come from native modern web parts / chrome; configure them, do not code them.

| Figma component | Node | Native feature | Notes |
|---|---|---|---|
| Suite Bar | `9:198` | SharePoint chrome | — |
| Institutional header (Desktop / Mobile / Team) | `9:234` | Site header + search | Site logo = `src/assets/brand/nspa-logo.png` |
| Mega Menu | `9:317` | Site menu of the NSPA Global Chrome (`components/SiteMenu.tsx`) | SharePoint global navigation (2 levels) of the site collection root; drawn under the header by `HeaderLayer.tsx` |
| Hero | `9:384` | **Built in SPFx** (on request): `nspaHero` | 1 main feature + 2 tiles from a list |
| Quick Links | `9:459` | **Built in SPFx** (on request): `nspaQuickLinks` | 8 destinations |
| News card | `9:481` | **Built in SPFx** (on request): `nspaNews` — native News web part cannot take the NSPA look on 2019/SE | Reads the **Site Pages** news posts (`PromotedState = 2`): banner, title, first publish date, author |
| Event card | `9:501` | **Built in SPFx** (on request): `nspaEvents`, reads a calendar list | — |
| People Directory | `9:502` | People web part | — |
| Footer | `9:535` | Not native in 2019/SE → **delivered by the Application Customizer (Bottom placeholder)** | |
| Document Library `9:542` / Issues log `9:846` | `9:108` | **Built in SPFx** (on request): `nspaDocumentLibrary`, `nspaIssuesLog` | Other libraries, list views and the column matrix stay native (column formatting: Basic Styled Syntax only) |
| Opportunity card | `9:1484` | List view formatting **or** part of the Opportunities web part | Decide with design |
| Governance advisory banner | `9:328` | **Application Customizer (Top placeholder)** — not native | |
| Action button / Status badge | `9:338`, `9:347` | Shared React components (`src/components/`) | |

## SPFx Custom (to implement)

| # | Figma component | Node | SPFx artifact | Library / fallback |
|---|---|---|---|---|
| 1 | Global navigation / simulated hub ("NSPA Network") + governance banner + footer | `9:999`, `9:328`, `9:535` | Application Customizer `nspaGlobalChrome` (Top + Bottom) | Custom React |
| 2 | DocumentCard (Publication / Policy) | `9:1025` | Web part `nspaDocumentCards` | `office-ui-fabric-react` DocumentCard |
| 3 | ListView + FilterBar + Pagination (Opportunity tracker) | `9:1032` | Web part `nspaOpportunities` + Property Pane `9:1378` | PnP v1 `ListView`; FilterBar/Pagination composed |
| 4 | Supplier registration · ProgressStepsIndicator | `9:1124` | Web part `nspaSupplierProgress` | PnP `ProgressStepsIndicator` if in the pinned v1, otherwise custom |
| 5 | ChartControl (Bars / Line / Donut) | `9:1175` | Web part `nspaProcurementKpis` | PnP v1.20 `ChartControl` (Chart.js 2.7.3) + accessible table |
| 6 | WorldMap | `9:1182` | Web part `nspaWorldMap` | Custom SVG (Natural Earth) + text list alternative |
| 7 | Carousel | `9:1199` | Web part `nspaCarousel` | Custom (pause / prev / next, no autoplay) |
| 8 | AccessibleAccordion | `9:1212` | Web part `nspaAccordion` | Custom (Enter/Space, aria-expanded) |
| 9 | PeoplePicker + LivePersona + SiteBreadcrumb + DynamicForm | `9:1226` | Web part `nspaRequestForm` | PnP v1 `PeoplePicker`; DynamicForm/LivePersona not in v1 → composed form |
| 10 | Celebrations & recognition (4 tabs) | `9:1291` | Web part `nspaCelebrations` | Fabric `Pivot` + list data |

Each web part's Property Pane → `getPropertyPaneConfiguration()`; the Opportunities one follows `9:1378` (`@pnp/spfx-property-controls` v1).

## Shared React components (`src/components/`)

Action button (`9:338`), Status badge (`9:347`), Section heading ("01 / NEWSROOM" + title + "All … →" link), Card shell.

## Status (2026-12-07)

All items above are implemented and `gulp bundle --ship` / `gulp package-solution --ship` succeed with no errors or lint warnings.

| Figma | Implemented in | PnP v1 / Fabric used | Composed fallback |
|---|---|---|---|
| Global nav, advisory, footer | `src/extensions/nspaGlobalChrome` | Fabric ContextualMenu | — |
| ListView + FilterBar + Pagination + Filters Pane | `src/webparts/nspaOpportunities` | PnP `ListView`, Fabric Checkbox/Dropdown/ContextualMenu | FilterBar, Pagination (server continuation) |
| Property Pane 340 | `NspaOpportunitiesWebPart.getPropertyPaneConfiguration()` | `PropertyFieldListPicker`, `PropertyFieldMultiSelect`, `PropertyFieldSwatchColorPicker`, `PropertyFieldToggleWithCallout` | ColumnPicker → MultiSelect of logical columns; ViewPicker → view presets; BrandFontPicker → Dropdown |
| Opportunity card | `nspaOpportunities/components/OpportunityCard.tsx` (preset "Opportunity cards") | — | — |
| DocumentCard | `src/webparts/nspaDocumentCards` | Fabric `DocumentCard*` | — |
| ProgressStepsIndicator | `src/webparts/nspaSupplierProgress` | List picker → `models/supplierSteps` | Steps component |
| ChartControl | `src/webparts/nspaProcurementKpis` (dashboard) and `src/webparts/nspaChart` (single chart, type picked by the editor) | PnP `ChartControl` via `src/components/Chart` + `ChartCard`; list picker → `models/kpis` / any list grouped by a column | Data table |
| WorldMap | `src/webparts/nspaWorldMap` | List picker → `models/locations` | Figma SVG + accessible markers |
| Carousel | `src/webparts/nspaCarousel` | List picker → `models/highlights` | Carousel component |
| AccessibleAccordion | `src/webparts/nspaAccordion` | List picker → `models/faq` | Accordion component |
| PeoplePicker + LivePersona + SiteBreadcrumb + DynamicForm | `src/webparts/nspaRequestForm` | PnP `PeoplePicker`, `TaxonomyPicker`, `SiteBreadcrumb` | Form + persona card |
| Celebrations & recognition | `src/webparts/nspaCelebrations` | — | WAI-ARIA tabs |
| Action button / Status badge / Editorial heading | `src/components/` | — | — |

Open points for design / business:
- Secondary swatch renders black in the Figma legend while the variable is `#102B49`.
- Accordion answers 2–3 and carousel slides 2–3 are placeholders (no copy/imagery in Figma).
- Global nav / footer URLs in `IGlobalChromeConfig.ts` are placeholders until the farm URLs are known.

## List and search components (pages NSPA 05–08)

| Figma component | Node | SPFx artifact | Notes |
|---|---|---|---|
| NSPA / Calendar | `36:150` | `nspaCalendar` (NSPA Calendar) | Month / week views of the Events calendar list; colour = `NspaEventCategory`. Mobile: agenda list (no mobile frame in Figma) |
| NSPA / SharePoint Search Results | `36:155` | `nspaSearchResults` (NSPA Search results) | `/_api/search/query`; tabs and refiners become KQL |
| NSPA / Discussion List | `36:161` | `nspaDiscussions` (NSPA Discussion list) | Replaces the earlier frameless layout. The author's department is not stored by Discussion Boards: shown as author · date |
| NSPA / Announcements List | `36:167` | `nspaAnnouncementsList` (NSPA Announcements list) | Announcements list (news posts come from Site Pages in `nspaNews`); Published / Archived by `NspaExpires` |

Shared pieces: `PanelHeader`, `ViewTabs`, `SelectButton`, `Icon` (the 9 SVGs of these frames) in `src/components/`.

## List grids (2026-12-08)

`nspaDocumentLibrary` and `nspaIssuesLog` use the shared grid `src/components/ListGrid` — the "PnP ListView + FilterBar + Pagination" pattern (`9:1032`) with the Command Bar (`9:683`), Filters Pane (`9:896`) and context menu (`9:1113`):

- **Property pane** (`src/common/grid/NspaGridWebPart.ts`): any list/library of the base template (no column check). Once a list is picked its columns are read (`SpRestService.getColumns`) and offered in `PropertyFieldMultiSelect` (*Visible columns*, = the Figma `PropertyFieldColumnPicker`) and `PropertyFieldOrder` (*Column order*); plus *Sort by*, *Descending*, *Items per page* and display toggles. Nothing picked → each web part's default columns.
- **Data** (`src/common/grid/GridService.ts`): `$select`/`$expand` built from the picked columns (person/lookup → `/Title`, `_x` names → `OData__x`), server continuation paging, filters on Choice/Boolean columns + "Title/Name contains". Libraries list files only (`FSObjType eq 0`).
- **Commands**: lists → *+ New* (`NewForm.aspx?Source=` back to the page), *Edit in grid view*; libraries → *Upload* (multiple files, `Files/add` without overwrite, the grid reloads). Shown when the web-level permission allows adding items.
- `nspaOpportunities` keeps its own tracker (filters and cards depend on the Opportunity model) but uses the same column picker (`src/common/grid/ColumnPicker.ts`): Title keeps the Figma cell (reference · title + audience), any other picked column renders by type from the raw row (`ListRepository` returns `rows` and takes extra `select`/`expand`). Pages saved with the old logical `visibleColumns` are migrated to internal names on load.

## Branch template (2026-12-14)

Frame `NSPA / Template · Branch · 1440` (`59:588`, page NSPA 02). Suite bar, header, mega menu, footer and the Document Library are the existing pieces; the branch introduction (breadcrumb, title, summary, remit) is the page header.

| Figma component | Node | SPFx artifact | Notes |
|---|---|---|---|
| Services module | `59:716` | `nspaServices` (NSPA Services and tools) | One card per Site Page picked and ordered in the property pane (title + page *Description*, link text typed per card); three per row, one on mobile |
| Branch navigation | `59:776` | `nspaBranchNavigation` (NSPA In this branch) | Site Pages picked in `PropertyFieldMultiSelect` and ordered in `PropertyFieldOrder`; the page being viewed gets the bluewash "Overview" style |
| Branch leadership | `59:828` | `nspaBranchLeadership` (NSPA Branch leadership) | `PropertyFieldPeoplePicker`; profile from `SP.UserProfiles.PeopleManager`, photo from `userphoto.aspx`; optional role override per person; optional photo upload per person in the property pane (scaled to 480 px, saved in *Site Assets* via `EnsureSiteAssetsLibrary`), which replaces the profile picture. The Figma portrait is mock data only (`src/mocks/assets/branch-leader.jpg`) |
| Branch contact | `59:786` | `nspaBranchContact` (NSPA Contact the branch) | Texts + NSPA / Action button (`9:338`) |

The three sidebar cards share `src/components/SidebarCard`; the page picker of Services and tools and In this branch is `src/common/PagePicker.ts`.
