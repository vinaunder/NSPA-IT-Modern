import { SpRestService, IPagedItems } from './SpRestService';
import { IListSchema, IMapContext } from '../models/ListSchema';
import { MOCKS } from '../mocks';

export interface IQueryOptions {
  /** Extra $filter, combined (and) with the schema's default filter. */
  filter?: string;
  /** Overrides the schema's default $orderby. */
  orderBy?: string;
  top?: number;
  /** Extra columns to read besides the schema's (the raw rows come back in IPagedItems.rows). */
  select?: string[];
  expand?: string[];
}

/** a ∪ b, keeping order. */
function union(a: string[], b: string[]): string[] {
  return (a || []).concat((b || []).filter((x: string) => (a || []).indexOf(x) < 0));
}

/** PnP list picker value meaning "no list selected". */
const NO_LIST: string = 'NO_LIST_SELECTED';

export function isListSelected(listId: string): boolean {
  return !!listId && listId !== NO_LIST;
}

export function createMapContext(webUrl: string): IMapContext {
  return { webUrl, origin: webUrl.replace(/^(https?:\/\/[^\/]+).*$/, '$1') };
}

/**
 * Reads a list through its model (IListSchema): REST $select/$expand/$orderby come
 * from the schema and every row is mapped to the model. Without a selected list it
 * returns the mock for that schema (src/mocks), so web parts work without lists.
 */
export class ListRepository<T> {
  constructor(
    private _rest: SpRestService,
    private _schema: IListSchema<T>,
    private _listId: string,
    private _context: IMapContext,
    private _mock?: () => T[]) { }

  public get isMock(): boolean { return !isListSelected(this._listId); }

  public get schema(): IListSchema<T> { return this._schema; }

  public get listId(): string { return this._listId; }

  /** The mock data for this list (also used when filtering client-side). */
  public mockItems(): T[] {
    const factory: () => T[] = this._mock || MOCKS[this._schema.key];
    return factory ? factory() : [];
  }

  public getItems(options?: IQueryOptions): Promise<T[]> {
    return this.getPage(options).then((page: IPagedItems<T>) => page.items);
  }

  /** First page (server continuation paging; follow with getNextPage). */
  public getPage(options?: IQueryOptions): Promise<IPagedItems<T>> {
    const o: IQueryOptions = options || {};
    if (this.isMock) {
      const all: T[] = this.mockItems();
      return Promise.resolve({ items: o.top ? all.slice(0, o.top) : all, totalCount: all.length });
    }
    const filters: string[] = [this._schema.filter, o.filter].filter((f: string) => !!f);
    return this._rest.getItems<any>(this._listId, union(this._schema.select, o.select), {
      expand: union(this._schema.expand, o.expand),
      filter: filters.length > 1 ? filters.map((f: string) => `(${f})`).join(' and ') : filters[0],
      orderBy: o.orderBy || this._schema.orderBy,
      top: o.top || 100
    }).then((page: IPagedItems<any>) => this._mapPage(page));
  }

  /**
   * Every item matching the query, following the server pages (options.top = page size, default 500),
   * up to maxItems (default 5000) to protect the browser. Mock mode: the whole mock.
   */
  public getAll(options?: IQueryOptions, maxItems: number = 5000): Promise<T[]> {
    const o: IQueryOptions = { ...(options || {}), top: (options && options.top) || 500 };
    if (this.isMock) { return Promise.resolve(this.mockItems()); }
    const collect: (page: IPagedItems<T>, items: T[]) => Promise<T[]> = (page: IPagedItems<T>, items: T[]) => {
      const all: T[] = items.concat(page.items);
      if (!page.nextLink || all.length >= maxItems) { return Promise.resolve(all.slice(0, maxItems)); }
      return this.getNextPage(page.nextLink).then((next: IPagedItems<T>) => collect(next, all));
    };
    return this.getPage(o).then((first: IPagedItems<T>) => collect(first, []));
  }

  public getNextPage(nextLink: string): Promise<IPagedItems<T>> {
    return this._rest.getPage<any>(nextLink).then((page: IPagedItems<any>) => this._mapPage(page));
  }

  /** Creates an item. In mock mode nothing is written and the promise resolves. */
  public addItem(body: { [field: string]: any }): Promise<void> {
    if (this.isMock) { return Promise.resolve(); }
    return this._rest.addItem(this._listId, body).then(() => undefined);
  }

  /** Server-relative URL of the list (for "+ New" / "Open list" links). */
  public getListUrl(): Promise<string> {
    return this.isMock ? Promise.resolve(undefined) : this._rest.getListUrl(this._listId);
  }

  private _mapPage(page: IPagedItems<any>): IPagedItems<T> {
    return {
      items: page.items.map((row: any) => this._schema.fromItem(row, this._context)),
      rows: page.items,
      nextLink: page.nextLink,
      totalCount: page.totalCount
    };
  }
}
