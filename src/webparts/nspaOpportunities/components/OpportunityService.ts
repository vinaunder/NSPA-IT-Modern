import { IPagedItems } from '../../../common/SpRestService';
import { ListRepository } from '../../../common/ListRepository';
import { IGridField, IGridMock, columnQuery } from '../../../common/grid/GridService';
import { IFieldDefinition } from '../../../models/ListSchema';
import {
  IOpportunity, OpportunityType, OpportunityStatus, OPPORTUNITY_FIELDS as F, OPPORTUNITIES_LIST
} from '../../../models/opportunities/Opportunity';
import { addDays } from '../../../common/format';

export interface IOpportunityFilters {
  types: OpportunityType[];
  statuses: OpportunityStatus[];
  /** Only notices closing within N days from today. */
  closingWithinDays?: number;
  category?: string;
}

export interface IOpportunityPage {
  items: IOpportunity[];
  /** Raw REST rows, same order as items: the columns picked in the property pane are read from them. */
  rows: any[];
  nextLink?: string;
  /** For sample data: index of the next page. */
  nextIndex?: number;
  totalCount: number;
}

export const EMPTY_FILTERS: IOpportunityFilters = { types: [], statuses: [] };

export type DefaultView = 'active' | 'next30' | 'all';

/** Columns of the Figma tracker (9:1032): Opportunity / ID, Type, Owner, Closing date, Status. */
export const DEFAULT_OPPORTUNITY_COLUMNS: string[] = ['Title', F.type, F.owner, F.closingDate, F.status];

/** Logical column keys of the earlier "Visible columns" setting → internal names (keeps saved pages working). */
export const LEGACY_COLUMNS: { [key: string]: string } = {
  type: F.type, owner: F.owner, category: F.category, closingDate: F.closingDate, status: F.status
};

export function filtersForView(view: DefaultView): IOpportunityFilters {
  switch (view) {
    case 'active': return { types: [], statuses: ['Active'] };
    case 'next30': return { types: [], statuses: [], closingWithinDays: 30 };
    default: return { types: [], statuses: [] };
  }
}

/** Opportunity → the REST row the list would return (sample data only). */
function sampleRow(o: IOpportunity): any {
  const row: any = { Id: o.id, Title: o.title };
  row[F.reference] = o.reference;
  row[F.type] = o.type;
  row[F.owner] = o.owner ? { Title: o.owner } : undefined;
  row[F.closingDate] = o.closingDate;
  row[F.status] = o.status;
  row[F.category] = o.category;
  row[F.audience] = o.audience;
  row[F.url] = o.url ? { Url: o.url, Description: o.reference } : undefined;
  row[F.documentUrl] = o.documentUrl ? { Url: o.documentUrl, Description: o.documentUrl } : undefined;
  return row;
}

/** Columns offered by the picker without a list: Title + the model's columns. */
export function opportunitySampleColumns(titleLabel: string): IGridMock {
  return {
    fields: [{ name: 'Title', title: titleLabel, type: 'Text' }].concat(OPPORTUNITIES_LIST.fields.map(
      (f: IFieldDefinition): IGridField => ({ name: f.name, title: f.displayName, type: f.type, choices: f.choices }))),
    rows: []
  };
}

/**
 * Loads opportunities through the list model (src/models/opportunities): server-side
 * filtering + continuation paging on the list, or client-side filtering of the mock.
 * Columns picked in the property pane beyond the model are added to $select.
 */
export class OpportunityService {
  constructor(private _repository: ListRepository<IOpportunity>) { }

  public get isSample(): boolean { return this._repository.isMock; }

  public getListUrl(): Promise<string> { return this._repository.getListUrl(); }

  public load(filters: IOpportunityFilters, pageSize: number, columns: IGridField[] = []): Promise<IOpportunityPage> {
    if (this.isSample) {
      return Promise.resolve(this._samplePage(filters, pageSize, 0));
    }
    const query: { select: string[]; expand: string[] } = columnQuery(columns);
    return this._repository.getPage({ filter: this._odataFilter(filters), top: pageSize, select: query.select, expand: query.expand })
      .then((page: IPagedItems<IOpportunity>) => ({
        items: page.items,
        rows: page.rows || [],
        nextLink: page.nextLink,
        totalCount: page.totalCount || 0
      }));
  }

  public loadNext(previous: IOpportunityPage, filters: IOpportunityFilters, pageSize: number): Promise<IOpportunityPage> {
    if (this.isSample) {
      return Promise.resolve(this._samplePage(filters, pageSize, previous.nextIndex || 0));
    }
    // The continuation link carries the $select of the first page
    return this._repository.getNextPage(previous.nextLink).then((page: IPagedItems<IOpportunity>) => ({
      items: page.items,
      rows: page.rows || [],
      nextLink: page.nextLink,
      totalCount: previous.totalCount
    }));
  }

  /** Closing date (indexed) is always the first clause so large lists stay under the view threshold. */
  private _odataFilter(f: IOpportunityFilters): string {
    const clauses: string[] = [];
    if (f.closingWithinDays) {
      const now: Date = new Date();
      clauses.push(`${F.closingDate} ge datetime'${now.toISOString()}'`);
      clauses.push(`${F.closingDate} le datetime'${addDays(now, f.closingWithinDays).toISOString()}'`);
    }
    if (f.types.length) {
      clauses.push(`(${f.types.map((t: string) => `${F.type} eq '${t}'`).join(' or ')})`);
    }
    if (f.statuses.length) {
      clauses.push(`(${f.statuses.map((s: string) => `${F.status} eq '${s}'`).join(' or ')})`);
    }
    if (f.category) {
      clauses.push(`substringof('${f.category.replace(/'/g, "''")}',${F.category})`);
    }
    return clauses.join(' and ');
  }

  private _samplePage(f: IOpportunityFilters, pageSize: number, start: number): IOpportunityPage {
    const now: number = Date.now();
    const all: IOpportunity[] = this._repository.mockItems().filter((o: IOpportunity) => {
      const closing: number = new Date(o.closingDate).getTime();
      if (f.closingWithinDays && (closing < now || closing > addDays(new Date(), f.closingWithinDays).getTime())) { return false; }
      if (f.types.length && f.types.indexOf(o.type) < 0) { return false; }
      if (f.statuses.length && f.statuses.indexOf(o.status) < 0) { return false; }
      if (f.category && (o.category || '').toLowerCase().indexOf(f.category.toLowerCase()) < 0) { return false; }
      return true;
    });
    const end: number = start + pageSize;
    const items: IOpportunity[] = all.slice(start, end);
    return {
      items,
      rows: items.map(sampleRow),
      nextIndex: end < all.length ? end : undefined,
      totalCount: all.length
    };
  }
}
