import * as React from 'react';
import { ListView, IViewField, SelectionMode } from '@pnp/spfx-controls-react/lib/ListView';
import { ContextualMenu, DirectionalHint, IContextualMenuItem } from 'office-ui-fabric-react/lib/ContextualMenu';
import { Spinner, SpinnerSize } from 'office-ui-fabric-react/lib/Spinner';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaCommonStrings';

import styles from './ListGrid.module.scss';
import {
  GridService, IGridField, IGridFilters, IGridPage, IGridSort, EMPTY_GRID_FILTERS, isFilterable, hasFilters
} from '../../common/grid/GridService';
import { renderCell, columnWidth, itemUrl, cellText, ICellContext } from './GridCell';
import { IListFormUrls, displayFormUrl, editFormUrl, newFormUrl } from '../../common/listForms';
import { GridFiltersPane, filterOptions } from './GridFiltersPane';
import { Pill } from '../Pill/Pill';
import { format, formatNumber } from '../../common/format';
import { copyText } from '../../common/clipboard';

export interface IListGridProps {
  service: GridService;
  /** Internal names picked in the property pane, in display order. */
  viewFields: string[];
  /** Used when nothing is picked yet. */
  defaultViewFields: string[];
  sort?: IGridSort;
  pageSize: number;
  showFilterBar: boolean;
  showFiltersPane: boolean;
  /** "+ New" / "Upload" / "Edit in grid view". */
  showCommands: boolean;
  /** Web-level permission hint; the server has the last word. */
  canAdd: boolean;
  /** Filters applied when the grid opens (e.g. "hide closed"), built from the resolved columns. */
  initialFilters?: (fields: IGridField[]) => IGridFilters;
  /** Changes when the settings behind initialFilters change, so the grid reopens with them. */
  initialFiltersKey?: string;
  /** Heading rendered above the grid (SectionHeading, title…). */
  heading?: React.ReactNode;
  /** Absolute URL of the web, e.g. https://intranet/sites/procurement */
  webUrl: string;
}

export interface IListGridState {
  fields?: IGridField[];
  listUrl?: string;
  /** Custom forms of the list (NSPA Blazor Load); {} = SharePoint's own forms. */
  formUrls?: IListFormUrls;
  filters: IGridFilters;
  page?: IGridPage;
  /** Pages already visited, for "Previous" with server continuation links. */
  history: IGridPage[];
  loading: boolean;
  error?: string;
  showPane: boolean;
  menu?: { row: any; target: HTMLElement };
  copied?: boolean;
  upload?: { busy: boolean; message: string; isError?: boolean };
}

/**
 * Figma: "PnP ListView + FilterBar + Pagination" (9:1032), Command Bar (9:683) and Filters Pane (9:896),
 * for any list or library: columns, sort and page size come from the property pane.
 * Paging uses the server continuation (odata.nextLink), never $skip, so large lists page correctly.
 */
export class ListGrid extends React.Component<IListGridProps, IListGridState> {
  private _request: number = 0;
  private _fileInput: HTMLInputElement;

  constructor(props: IListGridProps) {
    super(props);
    this.state = { filters: EMPTY_GRID_FILTERS, history: [], loading: true, showPane: props.showFiltersPane };
  }

  public componentDidMount(): void { this._init(this.props); }

  public componentWillUnmount(): void { this._request++; }

  public componentWillReceiveProps(next: IListGridProps): void {
    const p: IListGridProps = this.props;
    const sortKey: (s: IGridSort) => string = (s: IGridSort) => s ? `${s.field}|${s.descending}` : '';
    if (next.service !== p.service || (next.viewFields || []).join() !== (p.viewFields || []).join()
      || sortKey(next.sort) !== sortKey(p.sort) || next.pageSize !== p.pageSize || next.initialFiltersKey !== p.initialFiltersKey) {
      this._init(next);
    }
    if (next.showFiltersPane !== p.showFiltersPane) { this.setState({ showPane: next.showFiltersPane }); }
  }

  public render(): React.ReactElement<IListGridProps> {
    const s: IListGridState = this.state;
    const filterFields: IGridField[] = (s.fields || []).filter(isFilterable);
    return (
      <section className={styles.listGrid}>
        {this.props.heading}
        <div className={styles.layout}>
          <div className={styles.shell}>
            {this.props.showFilterBar && this._renderFilterBar()}
            <div className={styles.frame}>
              {this._renderCommandBar()}
              {s.upload && this._renderUploadMessage()}
              {s.loading || s.error || !s.page || !s.page.items.length
                ? this._renderState()
                : <div className={styles.listView}>
                    <ListView items={s.page.items} viewFields={this._viewFields()} compact={true} selectionMode={SelectionMode.none} />
                  </div>}
              {this._renderPagination()}
            </div>
          </div>
          {s.showPane && s.fields &&
            <GridFiltersPane fields={filterFields} filters={s.filters} keywordLabel={this._keywordLabel()}
              onApply={(f: IGridFilters) => this._applyFilters(f)} />}
        </div>
        {this.props.service.isMock && <p className={styles.note}>{strings.MockDataNote}</p>}
        {s.menu && this._renderContextMenu()}
      </section>
    );
  }

  // ------------------------------------------------------------ rendering ---

  /** Figma: FilterBar (9:1033) — one removable chip per active value. */
  private _renderFilterBar(): JSX.Element {
    const f: IGridFilters = this.state.filters;
    const fields: IGridField[] = this.state.fields || [];
    const chips: JSX.Element[] = [];
    if (f.keyword) {
      const label: string = `${this._keywordLabel()} “${f.keyword}”`;
      chips.push(
        <Pill key='keyword' tone='info' ariaLabel={`${strings.GridRemoveFilter} ${label}`}
          onClick={() => this._applyFilters({ ...f, keyword: undefined })}>{`${label}  ×`}</Pill>);
    }
    Object.keys(f.values).forEach((name: string) => {
      const field: IGridField = fields.filter((x: IGridField) => x.name === name)[0];
      (f.values[name] || []).forEach((value: string) => {
        const option: { key: string; text: string } = field ? filterOptions(field).filter((o: { key: string }) => o.key === value)[0] : undefined;
        const text: string = field && field.type === 'Boolean' ? `${field.title}: ${option ? option.text : value}` : (option ? option.text : value);
        chips.push(
          <Pill key={`${name}:${value}`} tone={/status/i.test(name) ? 'success' : 'info'} ariaLabel={`${strings.GridRemoveFilter} ${text}`}
            onClick={() => this._removeValue(name, value)}>{`${text}  ×`}</Pill>);
      });
    });
    return (
      <div className={styles.filterBar} role='group' aria-label={strings.GridActiveFilters}>
        {chips}
        <span className={styles.filterSummary}>{chips.length ? '' : strings.GridNoFilters}</span>
        {chips.length > 0 &&
          <button type='button' className={styles.textButton} onClick={() => this._applyFilters(EMPTY_GRID_FILTERS)}>
            {strings.GridClearFilters}
          </button>}
      </div>
    );
  }

  /**
   * Figma: Command Bar (9:683). New items use the list's new form (the custom one set by NSPA Blazor Load,
   * else SharePoint's); files are uploaded in place.
   */
  private _renderCommandBar(): JSX.Element {
    const listUrl: string = this.state.listUrl;
    const service: GridService = this.props.service;
    const canWrite: boolean = this.props.showCommands && this.props.canAdd && !!listUrl;
    const uploading: boolean = !!(this.state.upload && this.state.upload.busy);
    return (
      <div className={styles.commandBar}>
        <div className={styles.commands}>
          {canWrite && !service.isLibrary &&
            <a href={newFormUrl(this._cellContext())}><span aria-hidden='true'>+ </span>{strings.GridNew}</a>}
          {canWrite && service.isLibrary &&
            <button type='button' className={styles.commandButton} disabled={uploading}
              onClick={() => this._fileInput && this._fileInput.click()}>
              <span aria-hidden='true'>↑ </span>{strings.GridUpload}
            </button>}
          {canWrite && service.isLibrary &&
            <input type='file' multiple={true} className={styles.fileInput} tabIndex={-1} aria-hidden='true'
              ref={(el: HTMLInputElement) => { this._fileInput = el; }}
              onChange={(e: React.FormEvent<HTMLInputElement>) => this._upload(e.currentTarget)} />}
          {this.props.showCommands && listUrl && !service.isLibrary &&
            <a href={`${listUrl}/AllItems.aspx?ShowInGrid=True`}>{strings.GridEditInGrid}</a>}
          {listUrl &&
            <a href={service.isLibrary ? `${listUrl}/Forms/AllItems.aspx` : `${listUrl}/AllItems.aspx`}>
              {service.isLibrary ? strings.GridOpenLibrary : strings.GridOpenList}
            </a>}
        </div>
        <button type='button' className={styles.textButton} aria-pressed={this.state.showPane}
          onClick={() => this.setState({ showPane: !this.state.showPane })}>{strings.GridFilters}</button>
      </div>
    );
  }

  private _renderUploadMessage(): JSX.Element {
    const u: { busy: boolean; message: string; isError?: boolean } = this.state.upload;
    return (
      <div className={styles.uploadMessage} aria-live='polite'>
        <MessageBar messageBarType={u.isError ? MessageBarType.error : (u.busy ? MessageBarType.info : MessageBarType.success)}
          onDismiss={u.busy ? undefined : () => this.setState({ upload: undefined })}>
          {u.message}
        </MessageBar>
      </div>
    );
  }

  private _viewFields(): IViewField[] {
    const ctx: ICellContext = this._cellContext();
    const fields: IViewField[] = (this.state.fields || []).map((f: IGridField): IViewField => {
      const width: { minWidth: number; maxWidth?: number } = columnWidth(f, ctx.primaryField);
      return {
        name: f.name,
        displayName: f.title,
        sorting: false,
        isResizable: true,
        minWidth: width.minWidth,
        maxWidth: width.maxWidth,
        render: (row: any) => renderCell(f, row, ctx)
      };
    });
    fields.push({
      name: '__menu', displayName: '', minWidth: 24, maxWidth: 24,
      render: (row: any) => (
        <button type='button' className={styles.moreButton} aria-haspopup='true'
          aria-label={`${strings.GridMoreActions} ${this._rowLabel(row)}`}
          onClick={(e: React.MouseEvent<HTMLButtonElement>) => this.setState({ menu: { row, target: e.currentTarget }, copied: false })}>
          ···
        </button>
      )
    });
    return fields;
  }

  /** Figma: Context menu specimen (9:1113). */
  private _renderContextMenu(): JSX.Element {
    const row: any = this.state.menu.row;
    const ctx: ICellContext = this._cellContext();
    const listUrl: string = this.state.listUrl;
    const url: string = itemUrl(row, ctx);
    const items: IContextualMenuItem[] = [];
    if (ctx.isLibrary) {
      items.push({ key: 'open', name: strings.GridOpen, href: url, disabled: !url });
      if (listUrl && row.FileRef) {
        items.push({ key: 'download', name: strings.GridDownload,
          href: `${this.props.webUrl}/_layouts/15/download.aspx?SourceUrl=${encodeURIComponent(row.FileRef)}` });
        items.push({ key: 'properties', name: strings.GridProperties, href: displayFormUrl(row.Id, ctx) });
      }
    } else {
      items.push({ key: 'open', name: strings.GridOpenDetails, href: url, disabled: !url });
      if (listUrl && this.props.canAdd) {
        items.push({ key: 'edit', name: strings.GridEditItem, href: editFormUrl(row.Id, ctx) });
      }
    }
    items.push({
      key: 'copy', name: this.state.copied ? strings.GridLinkCopied : strings.GridCopyLink, disabled: !url,
      onClick: () => { copyText(url); this.setState({ copied: true }); return false; }
    });
    return (
      <ContextualMenu items={items} target={this.state.menu.target} directionalHint={DirectionalHint.bottomRightEdge}
        isBeakVisible={false} shouldFocusOnMount={true} onDismiss={() => this.setState({ menu: undefined })} />
    );
  }

  /** Figma: Pagination (9:752). The total is the list's item count, so it is only shown without filters. */
  private _renderPagination(): JSX.Element {
    const s: IListGridState = this.state;
    if (!s.page || !s.page.items.length) { return null; }
    const start: number = s.history.length * this.props.pageSize + 1;
    const end: number = start + s.page.items.length - 1;
    const hasNext: boolean = !!(s.page.nextLink || s.page.nextIndex);
    const filtered: boolean = hasFilters(s.filters) && !this.props.service.isMock;
    const summary: string = filtered
      ? format(strings.GridPageRange, start, end)
      : format(strings.GridPageSummary, start, end, formatNumber(s.page.totalCount));
    return (
      <div className={styles.pagination}>
        <span className={styles.pageSummary} aria-live='polite'>{summary}</span>
        {(s.history.length > 0 || hasNext) &&
          <span className={styles.pageButtons}>
            <button type='button' className={styles.textButton} disabled={!s.history.length || s.loading}
              onClick={() => this._previous()}>{`‹ ${strings.GridPrevious}`}</button>
            <button type='button' className={styles.textButton} disabled={!hasNext || s.loading}
              onClick={() => this._next()}>{`${strings.GridNext} ›`}</button>
          </span>}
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

  /** Resolves the columns (and the list URL), applies the initial filters and loads the first page. */
  private _init(props: IListGridProps): void {
    const request: number = ++this._request;
    this.setState({ loading: true, error: undefined, history: [] });
    props.service.getListUrl()
      .then((listUrl: string) => { if (request === this._request) { this.setState({ listUrl }); } })
      .catch(() => undefined);
    props.service.getFormUrls()
      .then((formUrls: IListFormUrls) => { if (request === this._request) { this.setState({ formUrls }); } });
    props.service.resolveFields(props.viewFields, props.defaultViewFields)
      .then((fields: IGridField[]) => {
        if (request !== this._request) { return undefined; }
        // A web part without initial filters returns undefined
        const filters: IGridFilters = (props.initialFilters && props.initialFilters(fields)) || EMPTY_GRID_FILTERS;
        this.setState({ fields, filters });
        return this._fetch(props, fields, filters, request);
      })
      .catch((e: Error) => { if (request === this._request) { this.setState({ loading: false, error: e.message }); } });
  }

  private _fetch(props: IListGridProps, fields: IGridField[], filters: IGridFilters, request: number): Promise<void> {
    return props.service.load(fields, filters, props.sort, props.pageSize)
      .then((page: IGridPage) => { if (request === this._request) { this.setState({ page, history: [], loading: false }); } });
  }

  private _applyFilters(filters: IGridFilters): void {
    const request: number = ++this._request;
    this.setState({ filters, loading: true, error: undefined });
    this._fetch(this.props, this.state.fields || [], filters, request)
      .catch((e: Error) => { if (request === this._request) { this.setState({ loading: false, error: e.message }); } });
  }

  private _removeValue(field: string, value: string): void {
    const f: IGridFilters = this.state.filters;
    const values: { [field: string]: string[] } = { ...f.values };
    values[field] = (values[field] || []).filter((v: string) => v !== value);
    this._applyFilters({ ...f, values });
  }

  private _next(): void {
    const current: IGridPage = this.state.page;
    const request: number = ++this._request;
    this.setState({ loading: true });
    this.props.service.loadNext(current, this.state.fields || [], this.state.filters, this.props.sort, this.props.pageSize)
      .then((page: IGridPage) => {
        if (request === this._request) { this.setState({ page, history: this.state.history.concat([current]), loading: false }); }
      })
      .catch((e: Error) => { if (request === this._request) { this.setState({ loading: false, error: e.message }); } });
  }

  private _previous(): void {
    const history: IGridPage[] = this.state.history.slice();
    const page: IGridPage = history.pop();
    this.setState({ page, history });
  }

  private _upload(input: HTMLInputElement): void {
    const files: File[] = [];
    for (let i: number = 0; i < (input.files ? input.files.length : 0); i++) { files.push(input.files[i]); }
    input.value = ''; // the same file can be picked again after an error
    if (!files.length) { return; }
    this.props.service.upload(files, (file: File) =>
      this.setState({ upload: { busy: true, message: format(strings.GridUploading, file.name) } }))
      .then(() => {
        this.setState({ upload: { busy: false, message: format(strings.GridUploaded, files.length) } });
        this._applyFilters(this.state.filters);
      })
      .catch((e: Error) => {
        this.setState({ upload: { busy: false, isError: true, message: `${strings.GridUploadError} ${e.message}` } });
        this._applyFilters(this.state.filters); // files uploaded before the error are listed
      });
  }

  // --------------------------------------------------------------- helpers ---

  private _cellContext(): ICellContext {
    const service: GridService = this.props.service;
    return {
      primaryField: service.primaryField,
      isLibrary: service.isLibrary,
      listUrl: this.state.listUrl,
      origin: this.props.webUrl.replace(/^(https?:\/\/[^\/]+).*$/, '$1'),
      webUrl: this.props.webUrl,
      listId: service.listId,
      formUrls: this.state.formUrls
    };
  }

  private _keywordLabel(): string {
    return this.props.service.isLibrary ? strings.GridKeywordName : strings.GridKeywordTitle;
  }

  /** Name / Title of a row for the "More actions" label (falls back to the ID). */
  private _rowLabel(row: any): string {
    const primary: IGridField = { name: this.props.service.primaryField, title: '', type: 'Text' };
    return cellText(primary, row) || `#${row.Id}`;
  }
}
