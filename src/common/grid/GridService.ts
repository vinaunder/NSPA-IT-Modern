import { SpRestService, IColumnInfo, IPagedItems, IContentTypeInfo } from '../SpRestService';
import { isListSelected } from '../ListRepository';
import { IListFormUrls, formUrlsFromContentTypes } from '../listForms';

/** A list column as the grid knows it. `name` is the internal name. */
export interface IGridField {
  name: string;
  title: string;
  /** SharePoint TypeAsString: Text, Note, Number, Currency, DateTime, Choice, MultiChoice, Boolean, User, UserMulti, Lookup, URL, File, Counter… */
  type: string;
  choices?: string[];
  /** Number shown as a percentage (0.5 → 50%), e.g. task % Complete. */
  percentage?: boolean;
}

/** Filters chosen in the Filters Pane / FilterBar. */
export interface IGridFilters {
  /** Text contained in the Title (lists) or Name (libraries). */
  keyword?: string;
  /** Internal name → accepted values (Choice columns; Boolean columns use '1' / '0'). */
  values: { [field: string]: string[] };
}

export interface IGridPage {
  /** Raw REST rows (odata=nometadata); read a column with cellValue(). */
  items: any[];
  nextLink?: string;
  /** Sample data: index of the next page. */
  nextIndex?: number;
  /** Item count of the list (unfiltered). */
  totalCount: number;
}

export interface IGridSort {
  field: string;
  descending: boolean;
}

/** Sample data for a grid web part without a list: the columns it offers and the rows (keyed by REST name). */
export interface IGridMock {
  fields: IGridField[];
  rows: any[];
}

export const EMPTY_GRID_FILTERS: IGridFilters = { values: {} };

/** Columns that are not shown even though SharePoint does not hide them (system or compliance columns). */
const EXCLUDED_NAMES: string[] = [
  'ContentType', 'AppAuthor', 'AppEditor', 'FolderChildCount', 'ItemChildCount', '_CopySource', '_CheckinComment',
  '_ComplianceFlags', '_ComplianceTag', '_ComplianceTagWrittenTime', '_ComplianceTagUserId', '_IsRecord',
  'ComplianceAssetId', 'MetaInfo', 'Attachments', '_ModerationComments'
];
const EXCLUDED_TYPES: string[] = [
  'Computed', 'ContentTypeId', 'Guid', 'ThreadIndex', 'ModStat', 'WorkflowStatus', 'Attachments',
  'AllDayEvent', 'Recurrence', 'CrossProjectLink', 'Calculated',
  // Task lists: "Related Items" (JSON of linked items)
  'RelatedItems'
];
/** Types the server can sort by. */
const SORTABLE_TYPES: string[] = ['Text', 'Number', 'Currency', 'DateTime', 'Choice', 'Boolean', 'Counter', 'File', 'Integer'];

/** "_UIVersionString" → "OData__UIVersionString": REST prefixes names that start with an underscore. */
export function restName(internalName: string): string {
  return internalName.charAt(0) === '_' ? `OData_${internalName}` : internalName;
}

/** $select / $expand that read the given columns (person and lookup columns as "Field/Title"). */
export function columnQuery(fields: IGridField[]): { select: string[]; expand: string[] } {
  const select: string[] = [];
  const expand: string[] = [];
  fields.forEach((f: IGridField) => {
    const name: string = restName(f.name);
    if (['User', 'UserMulti', 'Lookup', 'LookupMulti'].indexOf(f.type) >= 0) {
      if (select.indexOf(`${name}/Title`) < 0) { select.push(`${name}/Title`); expand.push(name); }
    } else if (select.indexOf(name) < 0) {
      select.push(name);
    }
  });
  return { select, expand };
}

export function cellValue(row: any, field: IGridField): any {
  return row ? row[restName(field.name)] : undefined;
}

export function isSortable(field: IGridField): boolean {
  return SORTABLE_TYPES.indexOf(field.type) >= 0;
}

/** Columns offered as filters: single Choice and Boolean. */
export function isFilterable(field: IGridField): boolean {
  return field.type === 'Choice' || field.type === 'Boolean';
}

export function hasFilters(f: IGridFilters): boolean {
  if (f.keyword) { return true; }
  return Object.keys(f.values).some((k: string) => f.values[k] && f.values[k].length > 0);
}

/**
 * Data access of the list grids (NSPA Document library, NSPA Issues log…): reads the columns
 * the editor picked, with server-side filters and continuation paging, so lists above the
 * 5,000-item threshold stay usable when the filters/sort use indexed columns.
 * Without a list it serves the web part's sample data, filtered and paged in memory.
 */
export class GridService {
  private _fields: Promise<IGridField[]>;
  private _forms: Promise<IListFormUrls>;

  constructor(
    private _rest: SpRestService,
    private _listId: string,
    private _isLibrary: boolean,
    private _mock: IGridMock) { }

  public get isMock(): boolean { return !isListSelected(this._listId); }

  public get isLibrary(): boolean { return this._isLibrary; }

  public get listId(): string { return this._listId; }

  /** Column that opens the item: Name for libraries, Title for lists. */
  public get primaryField(): string { return this._isLibrary ? 'FileLeafRef' : 'Title'; }

  /** Columns the editor can pick (read once per list). */
  public getAvailableFields(): Promise<IGridField[]> {
    if (!this._fields) {
      this._fields = this.isMock
        ? Promise.resolve(this._mock ? this._mock.fields : [])
        : this._rest.getColumns(this._listId).then((columns: IColumnInfo[]) => columns
            .filter((c: IColumnInfo) => this._isUsable(c))
            .map((c: IColumnInfo): IGridField => ({
              name: c.InternalName, title: c.Title, type: c.TypeAsString, choices: c.Choices, percentage: c.Percentage || undefined
            })));
      this._fields.catch(() => { this._fields = undefined; }); // allow a retry
    }
    return this._fields;
  }

  /**
   * The picked columns that exist in the list, in the picked order. Nothing picked (or none of
   * them exists) → `defaults`; still nothing → the primary column and Modified.
   */
  public resolveFields(picked: string[], defaults: string[]): Promise<IGridField[]> {
    return this.getAvailableFields().then((available: IGridField[]) => this.pickFields(available, picked, defaults));
  }

  /** Synchronous part of resolveFields, for the property pane. */
  public pickFields(available: IGridField[], picked: string[], defaults: string[]): IGridField[] {
    const pick: (names: string[]) => IGridField[] = (names: string[]) => (names || [])
      .map((n: string) => available.filter((f: IGridField) => f.name === n)[0])
      .filter((f: IGridField) => !!f);
    let fields: IGridField[] = pick(picked);
    if (!fields.length) { fields = pick(defaults); }
    if (!fields.length) { fields = pick([this.primaryField, 'Modified']); }
    return fields;
  }

  /**
   * Custom New / Edit / Display form URLs set on the list's content types (NSPA Blazor Load), read
   * once per list. {} = SharePoint's own forms (also in mock mode and when they cannot be read).
   */
  public getFormUrls(): Promise<IListFormUrls> {
    if (!this._forms) {
      this._forms = this.isMock
        ? Promise.resolve({})
        : this._rest.getListContentTypes(this._listId)
            .then((contentTypes: IContentTypeInfo[]) => formUrlsFromContentTypes(contentTypes))
            .catch(() => ({}));
    }
    return this._forms;
  }

  public getListUrl(): Promise<string> {
    return this.isMock ? Promise.resolve(undefined) : this._rest.getListUrl(this._listId);
  }

  public load(fields: IGridField[], filters: IGridFilters, sort: IGridSort, pageSize: number): Promise<IGridPage> {
    if (this.isMock) {
      return Promise.resolve(this._mockPage(fields, filters, sort, pageSize, 0));
    }
    const query: { select: string[]; expand: string[] } = this._select(fields);
    return this._rest.getItems<any>(this._listId, query.select, {
      expand: query.expand,
      filter: this._odataFilter(fields, filters),
      orderBy: sort && sort.field ? `${restName(sort.field)} ${sort.descending ? 'desc' : 'asc'}` : 'Modified desc',
      top: pageSize
    }).then((page: IPagedItems<any>) => ({ items: page.items, nextLink: page.nextLink, totalCount: page.totalCount || 0 }));
  }

  public loadNext(previous: IGridPage, fields: IGridField[], filters: IGridFilters, sort: IGridSort, pageSize: number): Promise<IGridPage> {
    if (this.isMock) {
      return Promise.resolve(this._mockPage(fields, filters, sort, pageSize, previous.nextIndex || 0));
    }
    return this._rest.getPage<any>(previous.nextLink)
      .then((page: IPagedItems<any>) => ({ items: page.items, nextLink: page.nextLink, totalCount: previous.totalCount }));
  }

  /** Uploads files one after another to the library root folder. */
  public upload(files: File[], onProgress: (file: File) => void): Promise<void> {
    return this.getListUrl().then((folder: string) => files.reduce(
      (chain: Promise<void>, file: File) => chain.then(() => {
        onProgress(file);
        return this._rest.uploadFile(folder, file.name, file);
      }),
      Promise.resolve()));
  }

  private _isUsable(c: IColumnInfo): boolean {
    if (EXCLUDED_NAMES.indexOf(c.InternalName) >= 0 || EXCLUDED_TYPES.indexOf(c.TypeAsString) >= 0) { return false; }
    // Read-only lookups are system columns (check-in comment, child counts…)
    if (c.ReadOnlyField && (c.TypeAsString === 'Lookup' || c.TypeAsString === 'LookupMulti')) { return false; }
    // Libraries: the file name is the "File" column; Title is optional metadata and stays available
    return this._isLibrary || c.TypeAsString !== 'File';
  }

  private _select(fields: IGridField[]): { select: string[]; expand: string[] } {
    const query: { select: string[]; expand: string[] } = columnQuery(fields);
    const base: string[] = this._isLibrary ? ['Id', 'FileRef', 'FileLeafRef', 'File_x0020_Type'] : ['Id'];
    return { select: base.concat(query.select.filter((s: string) => base.indexOf(s) < 0)), expand: query.expand };
  }

  /** Files only for libraries (FSObjType is indexed), then the filters; text values are escaped. */
  private _odataFilter(fields: IGridField[], f: IGridFilters): string {
    const clauses: string[] = [];
    const quote: (v: string) => string = (v: string) => `'${v.replace(/'/g, `''`)}'`;
    if (this._isLibrary) { clauses.push('FSObjType eq 0'); }
    Object.keys(f.values).forEach((name: string) => {
      const values: string[] = f.values[name] || [];
      if (!values.length) { return; }
      const field: IGridField = fields.filter((x: IGridField) => x.name === name)[0];
      const isBoolean: boolean = field && field.type === 'Boolean';
      const parts: string[] = values.map((v: string) => `${restName(name)} eq ${isBoolean ? (v === '1' ? 1 : 0) : quote(v)}`);
      clauses.push(parts.length > 1 ? `(${parts.join(' or ')})` : parts[0]);
    });
    if (f.keyword) {
      clauses.push(`substringof(${quote(f.keyword)},${this.primaryField})`);
    }
    return clauses.join(' and ');
  }

  private _mockPage(fields: IGridField[], f: IGridFilters, sort: IGridSort, pageSize: number, start: number): IGridPage {
    const keyword: string = (f.keyword || '').toLowerCase();
    let rows: any[] = (this._mock ? this._mock.rows : []).filter((row: any) => {
      const matchesValues: boolean = Object.keys(f.values).every((name: string) => {
        const values: string[] = f.values[name] || [];
        if (!values.length) { return true; }
        const value: any = row[restName(name)];
        const text: string = typeof value === 'boolean' ? (value ? '1' : '0') : String(value);
        return values.indexOf(text) >= 0;
      });
      return matchesValues && (!keyword || String(row[this.primaryField] || '').toLowerCase().indexOf(keyword) >= 0);
    });
    if (sort && sort.field) {
      const key: string = restName(sort.field);
      rows = rows.slice().sort((a: any, b: any) => {
        const x: any = a[key];
        const y: any = b[key];
        const order: number = x === y ? 0 : (x === undefined || x === null || x < y ? -1 : 1);
        return sort.descending ? -order : order;
      });
    }
    const end: number = start + pageSize;
    return { items: rows.slice(start, end), nextIndex: end < rows.length ? end : undefined, totalCount: rows.length };
  }
}
