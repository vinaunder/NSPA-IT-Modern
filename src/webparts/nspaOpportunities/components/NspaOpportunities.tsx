import * as React from 'react';
import { ListView, IViewField, SelectionMode } from '@pnp/spfx-controls-react/lib/ListView';
import { ContextualMenu, DirectionalHint, IContextualMenuItem } from 'office-ui-fabric-react/lib/ContextualMenu';
import { Spinner, SpinnerSize } from 'office-ui-fabric-react/lib/Spinner';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaOpportunitiesWebPartStrings';

import styles from './NspaOpportunities.module.scss';
import { INspaOpportunitiesProps } from './INspaOpportunitiesProps';
import { IOpportunityFilters, IOpportunityPage, filtersForView, DEFAULT_OPPORTUNITY_COLUMNS } from './OpportunityService';
import { IGridField } from '../../../common/grid/GridService';
import { renderCell, columnWidth, ICellContext } from '../../../components/ListGrid/GridCell';
import { OpportunityCard } from './OpportunityCard';
import { FiltersPane } from './FiltersPane';
import { IOpportunity, OpportunityType, OpportunityStatus, OPPORTUNITY_FIELDS as F } from '../../../models/opportunities/Opportunity';
import { formatNumber, css } from '../../../common/format';
import { copyText } from '../../../common/clipboard';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { Pill } from '../../../components/Pill/Pill';

const fileIcon: string = require('../assets/filetype-file.svg');

/** Column widths of the Figma tracker (9:1032) for the model's columns. */
const FIGMA_WIDTHS: { [name: string]: { minWidth: number; maxWidth?: number } } = {};
FIGMA_WIDTHS[F.type] = { minWidth: 62, maxWidth: 62 };
FIGMA_WIDTHS[F.owner] = { minWidth: 140, maxWidth: 140 };
FIGMA_WIDTHS[F.category] = { minWidth: 100, maxWidth: 120 };
FIGMA_WIDTHS[F.closingDate] = { minWidth: 126, maxWidth: 126 };
FIGMA_WIDTHS[F.status] = { minWidth: 104, maxWidth: 104 };

export interface INspaOpportunitiesState {
  filters: IOpportunityFilters;
  page?: IOpportunityPage;
  /** Pages already visited, for "Previous" with server continuation tokens. */
  history: IOpportunityPage[];
  loading: boolean;
  error?: string;
  showPane: boolean;
  menu?: { item: IOpportunity; target: HTMLElement };
  copied?: boolean;
  /** Tracker columns resolved from the picked internal names. */
  fields?: IGridField[];
}

/** A tracker row: the model (title cell, filters, menu) and the raw row (any picked column). */
interface ITrackerRow {
  item: IOpportunity;
  row: any;
}

/**
 * Figma: "PnP ListView + FilterBar + Pagination" (9:1032) with the Filters Pane
 * (9:896), and the "Opportunity cards" layout (9:1484) for the Intranet Home.
 */
export default class NspaOpportunities extends React.Component<INspaOpportunitiesProps, INspaOpportunitiesState> {
  private _request: number = 0;

  constructor(props: INspaOpportunitiesProps) {
    super(props);
    this.state = {
      filters: filtersForView(props.defaultView),
      history: [],
      loading: true,
      showPane: props.showFiltersPane
    };
  }

  public componentDidMount(): void {
    this._load(this.state.filters);
  }

  public componentWillUnmount(): void { this._request++; }

  public componentWillReceiveProps(next: INspaOpportunitiesProps): void {
    if (next.service !== this.props.service || next.defaultView !== this.props.defaultView || next.pageSize !== this.props.pageSize
      || next.columns !== this.props.columns || (next.viewFields || []).join() !== (this.props.viewFields || []).join()
      || next.layout !== this.props.layout) {
      const filters: IOpportunityFilters = filtersForView(next.defaultView);
      this.setState({ filters, history: [] });
      this._load(filters, next);
    }
    if (next.showFiltersPane !== this.props.showFiltersPane) {
      this.setState({ showPane: next.showFiltersPane });
    }
  }

  public render(): React.ReactElement<INspaOpportunitiesProps> {
    const p: INspaOpportunitiesProps = this.props;
    const rootClass: string = css(styles.nspaOpportunities, p.brandFont === 'segoe' && styles.segoe);
    return (
      <section className={rootClass}>
        {p.title && <SectionHeading eyebrow={p.eyebrow} title={p.title} linkText={p.linkText} linkUrl={p.linkUrl} />}
        {p.service.isSample && <p className={styles.sampleNote}>{strings.SampleDataNote}</p>}
        {p.layout === 'cards' ? this._renderCards() : this._renderTracker()}
        {p.disclaimer && <p className={styles.disclaimer}>{p.disclaimer}</p>}
      </section>
    );
  }

  // ---------------------------------------------------------------- cards ---
  private _renderCards(): JSX.Element {
    const s: INspaOpportunitiesState = this.state;
    if (s.loading || s.error || !s.page || !s.page.items.length) { return this._renderState(); }
    return (
      <div className={styles.cards}>
        {s.page.items.map((o: IOpportunity) =>
          <OpportunityCard key={o.id} item={o} accentColor={this.props.accentColor}
            showAudience={this.props.showAudienceLabels}
            viewNoticeText={strings.ViewNotice} closesText={strings.Closes} closedText={strings.Closed} />)}
      </div>
    );
  }

  // -------------------------------------------------------------- tracker ---
  private _renderTracker(): JSX.Element {
    const s: INspaOpportunitiesState = this.state;
    return (
      <div className={styles.trackerLayout}>
        <div className={styles.listViewShell}>
          {this.props.showFilterBar && this._renderFilterBar()}
          <div className={styles.listFrame}>
            {this._renderCommandBar()}
            {s.loading || s.error || !s.page || !s.page.items.length
              ? this._renderState()
              : <div className={styles.listView}>
                  <ListView items={this._trackerRows(s.page)} viewFields={this._viewFields()}
                    compact={true} selectionMode={SelectionMode.none} />
                </div>}
            {this._renderPagination()}
          </div>
        </div>
        {s.showPane && <FiltersPane filters={s.filters} onApply={(f: IOpportunityFilters) => this._applyFilters(f)} />}
        {s.menu && this._renderContextMenu()}
      </div>
    );
  }

  /** Figma: FilterBar (9:1033) — removable chips for the active filters. */
  private _renderFilterBar(): JSX.Element {
    const f: IOpportunityFilters = this.state.filters;
    const hasFilters: boolean = !!(f.types.length || f.statuses.length || f.closingWithinDays || f.category);
    return (
      <div className={styles.filterBar} role='group' aria-label={strings.ActiveFilters}>
        {f.types.map((t: OpportunityType) =>
          <Pill key={t} tone='info' ariaLabel={`${strings.RemoveFilter} ${t}`}
            onClick={() => this._applyFilters({ ...f, types: f.types.filter((x: string) => x !== t) })}>{`${t}  ×`}</Pill>)}
        {f.statuses.map((st: OpportunityStatus) =>
          <Pill key={st} tone={st === 'Active' ? 'success' : st === 'Pending' ? 'pending' : st === 'Overdue' ? 'danger' : 'closed'}
            ariaLabel={`${strings.RemoveFilter} ${st}`}
            onClick={() => this._applyFilters({ ...f, statuses: f.statuses.filter((x: string) => x !== st) })}>{`${st}  ×`}</Pill>)}
        {f.category &&
          <Pill tone='info' ariaLabel={`${strings.RemoveFilter} ${f.category}`}
            onClick={() => this._applyFilters({ ...f, category: undefined })}>{`${f.category}  ×`}</Pill>}
        <span className={styles.filterSummary}>
          {f.closingWithinDays ? strings.ClosingWithin.replace('{0}', String(f.closingWithinDays)) : (hasFilters ? '' : strings.NoFilters)}
        </span>
        {hasFilters &&
          <button type='button' className={styles.textButton} style={this._accent()}
            onClick={() => this._applyFilters({ types: [], statuses: [] })}>{strings.ClearFilters}</button>}
      </div>
    );
  }

  /** Figma: Command Bar (9:683). Links go to the native list experience. */
  private _renderCommandBar(): JSX.Element {
    const listUrl: string = this.props.listUrl;
    return (
      <div className={styles.commandBar} style={this._accent()}>
        <div className={styles.commands}>
          {listUrl && <a href={`${listUrl}/NewForm.aspx`}>{strings.New}</a>}
          {listUrl && <a href={`${listUrl}/AllItems.aspx?ShowInGrid=True`}>{strings.EditInGrid}</a>}
          {listUrl && <a href={listUrl}>{strings.OpenList}</a>}
        </div>
        <button type='button' className={styles.textButton} aria-pressed={this.state.showPane}
          onClick={() => this.setState({ showPane: !this.state.showPane })}>{strings.Filters}</button>
      </div>
    );
  }

  /** Pairs each opportunity with its raw row for the ListView. */
  private _trackerRows(page: IOpportunityPage): ITrackerRow[] {
    return page.items.map((item: IOpportunity, i: number): ITrackerRow => ({ item, row: page.rows[i] || {} }));
  }

  /**
   * Columns picked in the property pane. Title keeps the Figma cell (reference · title, notice link,
   * audience label); every other column renders by type (status badge, date, person…).
   */
  private _viewFields(): IViewField[] {
    const ctx: ICellContext = { primaryField: 'Title', isLibrary: false, listUrl: this.props.listUrl, origin: '' };
    const fields: IViewField[] = (this.state.fields || []).map((f: IGridField): IViewField => {
      if (f.name === 'Title') {
        return {
          name: 'Title', displayName: strings.ColTitle, minWidth: 220, sorting: false,
          render: (r: ITrackerRow) => (
            <span className={styles.titleCell}>
              <img src={fileIcon} width={16} height={16} alt='' role='presentation' />
              <a href={r.item.url || '#'} className={styles.titleLink}>{`${r.item.reference}  ·  ${r.item.title}`}</a>
              {this.props.showAudienceLabels && r.item.audience && <Pill tone='info'>{r.item.audience}</Pill>}
            </span>
          )
        };
      }
      const width: { minWidth: number; maxWidth?: number } = FIGMA_WIDTHS[f.name] || columnWidth(f, 'Title');
      return {
        name: f.name, displayName: f.title, sorting: false, isResizable: true,
        minWidth: width.minWidth, maxWidth: width.maxWidth,
        render: (r: ITrackerRow) => renderCell(f, r.row, ctx)
      };
    });
    fields.push({
      name: 'menu', displayName: '', minWidth: 24, maxWidth: 24,
      render: (r: ITrackerRow) => this._renderMoreButton(r.item)
    });
    return fields;
  }

  private _renderMoreButton(o: IOpportunity): JSX.Element {
    return (
      <button type='button' className={styles.moreButton} aria-haspopup='true'
        aria-label={`${strings.MoreActions} ${o.reference}`}
        onClick={(e: React.MouseEvent<HTMLButtonElement>) => this.setState({ menu: { item: o, target: e.currentTarget }, copied: false })}>
        ···
      </button>
    );
  }

  /** Figma: Context menu specimen (9:1113). */
  private _renderContextMenu(): JSX.Element {
    const o: IOpportunity = this.state.menu.item;
    const items: IContextualMenuItem[] = [
      { key: 'open', name: strings.OpenDetails, href: o.url || '#' },
      { key: 'copy', name: this.state.copied ? strings.LinkCopied : strings.CopyLink, onClick: () => { this._copyLink(o); return false; } },
      { key: 'doc', name: strings.OpenRelatedDocument, href: o.documentUrl, disabled: !o.documentUrl }
    ];
    return (
      <ContextualMenu items={items} target={this.state.menu.target} directionalHint={DirectionalHint.bottomRightEdge}
        isBeakVisible={false} shouldFocusOnMount={true} onDismiss={() => this.setState({ menu: undefined })} />
    );
  }

  /** Figma: Pagination (9:752) — server continuation, not $skip. */
  private _renderPagination(): JSX.Element {
    const s: INspaOpportunitiesState = this.state;
    if (!s.page || !s.page.items.length) { return null; }
    const start: number = s.history.length * this.props.pageSize + 1;
    const end: number = start + s.page.items.length - 1;
    const hasNext: boolean = !!(s.page.nextLink || s.page.nextIndex);
    const summary: string = strings.PageSummary
      .replace('{0}', String(start)).replace('{1}', String(end)).replace('{2}', formatNumber(s.page.totalCount));
    return (
      <div className={styles.pagination}>
        <span className={styles.pageSummary} aria-live='polite'>{`${summary}  ·  ${strings.IndexedFilter}`}</span>
        <span className={styles.pageButtons} style={this._accent()}>
          <button type='button' className={styles.textButton} disabled={!s.history.length || s.loading}
            onClick={() => this._previous()}>{`‹ ${strings.Previous}`}</button>
          <button type='button' className={styles.textButton} disabled={!hasNext || s.loading}
            onClick={() => this._next()}>{`${strings.Next} ›`}</button>
        </span>
      </div>
    );
  }

  private _renderState(): JSX.Element {
    if (this.state.loading) {
      return <div className={styles.state}><Spinner size={SpinnerSize.medium} label={strings.Loading} /></div>;
    }
    if (this.state.error) {
      return (
        <div className={styles.state}>
          <MessageBar messageBarType={MessageBarType.error}>{`${strings.LoadError} ${this.state.error}`}</MessageBar>
        </div>
      );
    }
    return <div className={styles.state}><p className={styles.empty}>{strings.Empty}</p></div>;
  }

  // ------------------------------------------------------------------ data ---
  /** Resolves the picked columns (cached per list), then loads the first page with them in $select. */
  private _load(filters: IOpportunityFilters, props: INspaOpportunitiesProps = this.props): void {
    const size: number = props.layout === 'cards' ? Math.min(props.pageSize, 6) : props.pageSize;
    const request: number = ++this._request;
    this.setState({ loading: true, error: undefined });
    const columns: Promise<IGridField[]> = props.layout === 'cards'
      ? Promise.resolve([])
      : props.columns.resolveFields(props.viewFields, DEFAULT_OPPORTUNITY_COLUMNS);
    columns
      .then((fields: IGridField[]) => props.service.load(filters, size, fields)
        .then((page: IOpportunityPage) => {
          if (request === this._request) { this.setState({ fields, page, history: [], loading: false }); }
        }))
      .catch((e: Error) => { if (request === this._request) { this.setState({ loading: false, error: e.message }); } });
  }

  private _applyFilters(filters: IOpportunityFilters): void {
    this.setState({ filters });
    this._load(filters);
  }

  private _next(): void {
    const current: IOpportunityPage = this.state.page;
    const request: number = ++this._request;
    this.setState({ loading: true });
    this.props.service.loadNext(current, this.state.filters, this.props.pageSize)
      .then((page: IOpportunityPage) => {
        if (request === this._request) { this.setState({ page, history: this.state.history.concat([current]), loading: false }); }
      })
      .catch((e: Error) => { if (request === this._request) { this.setState({ loading: false, error: e.message }); } });
  }

  private _previous(): void {
    const history: IOpportunityPage[] = this.state.history.slice();
    const page: IOpportunityPage = history.pop();
    this.setState({ page, history });
  }

  private _copyLink(o: IOpportunity): void {
    copyText(o.url && o.url !== '#' ? o.url : window.location.href);
    this.setState({ copied: true });
  }

  private _accent(): React.CSSProperties {
    return this.props.accentColor ? { color: this.props.accentColor } : undefined;
  }
}
