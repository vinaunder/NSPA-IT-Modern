import { IPagedItems } from '../../../common/SpRestService';
import { ListRepository } from '../../../common/ListRepository';
import { IOpportunity, OpportunityType, OpportunityStatus, OPPORTUNITY_FIELDS as F } from '../../../models/opportunities/Opportunity';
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
  nextLink?: string;
  /** For sample data: index of the next page. */
  nextIndex?: number;
  totalCount: number;
}

export const EMPTY_FILTERS: IOpportunityFilters = { types: [], statuses: [] };

export type DefaultView = 'active' | 'next30' | 'all';

export function filtersForView(view: DefaultView): IOpportunityFilters {
  switch (view) {
    case 'active': return { types: [], statuses: ['Active'] };
    case 'next30': return { types: [], statuses: [], closingWithinDays: 30 };
    default: return { types: [], statuses: [] };
  }
}

/**
 * Loads opportunities through the list model (src/models/opportunities): server-side
 * filtering + continuation paging on the list, or client-side filtering of the mock.
 */
export class OpportunityService {
  constructor(private _repository: ListRepository<IOpportunity>) { }

  public get isSample(): boolean { return this._repository.isMock; }

  public getListUrl(): Promise<string> { return this._repository.getListUrl(); }

  public load(filters: IOpportunityFilters, pageSize: number): Promise<IOpportunityPage> {
    if (this.isSample) {
      return Promise.resolve(this._samplePage(filters, pageSize, 0));
    }
    return this._repository.getPage({ filter: this._odataFilter(filters), top: pageSize }).then((page: IPagedItems<IOpportunity>) => ({
      items: page.items,
      nextLink: page.nextLink,
      totalCount: page.totalCount || 0
    }));
  }

  public loadNext(previous: IOpportunityPage, filters: IOpportunityFilters, pageSize: number): Promise<IOpportunityPage> {
    if (this.isSample) {
      return Promise.resolve(this._samplePage(filters, pageSize, previous.nextIndex || 0));
    }
    return this._repository.getNextPage(previous.nextLink).then((page: IPagedItems<IOpportunity>) => ({
      items: page.items,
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
    return {
      items: all.slice(start, end),
      nextIndex: end < all.length ? end : undefined,
      totalCount: all.length
    };
  }
}
