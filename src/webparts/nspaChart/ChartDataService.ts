import { SpRestService, IColumnInfo, IPagedItems } from '../../common/SpRestService';
import { restName } from '../../common/grid/GridService';
import { labelOf } from '../../models/ListSchema';
import { IChartPoint } from '../../models/chart/ChartSeries';

/**
 * Reads any list of the site and groups its items into chart points:
 * one category per value of `categoryField`, measured as the item count or the sum / average of
 * a Number or Currency column. Everything is read through SpRestService (server continuation
 * paging, only the two columns needed), so it works on SharePoint 2019 / SE and on large lists
 * up to MAX_ITEMS items.
 */

export type ChartAggregation = 'count' | 'sum' | 'average';
export type ChartSort = 'none' | 'valueDesc' | 'valueAsc' | 'label';
export type DateGrouping = 'day' | 'month' | 'year';

export interface IChartQuery {
  listId: string;
  categoryField: string;
  /** Number/Currency column; '' with aggregation 'count'. */
  valueField: string;
  aggregation: ChartAggregation;
  dateGrouping: DateGrouping;
  sort: ChartSort;
  /** Categories beyond this number are added up as "Other" (0 = no limit). */
  maxCategories: number;
}

export interface IChartLabels {
  blank: string;
  other: string;
  yes: string;
  no: string;
}

/** Column types that can group the items. */
const CATEGORY_TYPES: string[] = [
  'Text', 'Choice', 'MultiChoice', 'Boolean', 'User', 'UserMulti', 'Lookup', 'LookupMulti', 'DateTime', 'TaxonomyFieldType',
  'TaxonomyFieldTypeMulti'
];
/** Column types that can be added up. */
const VALUE_TYPES: string[] = ['Number', 'Currency', 'Integer'];
/** Hidden from the pickers even though SharePoint shows them. */
const EXCLUDED: string[] = ['ContentType', 'AppAuthor', 'AppEditor', '_UIVersionString', 'FileLeafRef', 'LinkFilename'];
/** Safety limit: 20 pages of 5,000 items. */
const MAX_ITEMS: number = 100000;
const PAGE_SIZE: number = 5000;
const MONTHS: string[] = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

export function isCategoryColumn(c: IColumnInfo): boolean {
  return CATEGORY_TYPES.indexOf(c.TypeAsString) >= 0 && EXCLUDED.indexOf(c.InternalName) < 0;
}

export function isValueColumn(c: IColumnInfo): boolean {
  return VALUE_TYPES.indexOf(c.TypeAsString) >= 0 && EXCLUDED.indexOf(c.InternalName) < 0;
}

/** Running total of one category. */
interface IBucket {
  key: string;
  label: string;
  sum: number;
  count: number;
}

export class ChartDataService {
  private _columns: { [listId: string]: Promise<IColumnInfo[]> } = {};

  constructor(private _rest: SpRestService, private _labels: IChartLabels) { }

  /** Visible columns of the list (read once per list). */
  public getColumns(listId: string): Promise<IColumnInfo[]> {
    if (!this._columns[listId]) {
      this._columns[listId] = this._rest.getColumns(listId);
      this._columns[listId].catch(() => { delete this._columns[listId]; }); // allow a retry
    }
    return this._columns[listId];
  }

  public load(q: IChartQuery): Promise<IChartPoint[]> {
    return this.getColumns(q.listId).then((columns: IColumnInfo[]) => {
      const category: IColumnInfo = columns.filter((c: IColumnInfo) => c.InternalName === q.categoryField)[0];
      if (!category) { return Promise.reject(new Error(`Column "${q.categoryField}" not found.`)); }
      const value: IColumnInfo = q.aggregation === 'count' ? undefined
        : columns.filter((c: IColumnInfo) => c.InternalName === q.valueField)[0];
      if (q.aggregation !== 'count' && !value) { return Promise.reject(new Error(`Column "${q.valueField}" not found.`)); }

      const lookup: boolean = ['User', 'UserMulti', 'Lookup', 'LookupMulti'].indexOf(category.TypeAsString) >= 0;
      const categoryName: string = restName(category.InternalName);
      const select: string[] = ['Id', lookup ? `${categoryName}/Title` : categoryName];
      if (value) { select.push(restName(value.InternalName)); }
      return this._readAll(q.listId, select, lookup ? [categoryName] : [])
        .then((rows: any[]) => this.group(rows, q, category, value));
    });
  }

  /** Groups the REST rows into points. */
  public group(rows: any[], q: IChartQuery, category: IColumnInfo, value: IColumnInfo): IChartPoint[] {
    const buckets: { [key: string]: IBucket } = {};
    const order: string[] = [];
    rows.forEach((row: any) => {
      const amount: number = value ? parseFloat(row[restName(value.InternalName)]) : 1;
      if (value && isNaN(amount)) { return; } // empty values do not count in sums and averages
      this._categories(row[restName(category.InternalName)], category, q.dateGrouping).forEach((c: { key: string; label: string }) => {
        if (!buckets[c.key]) {
          buckets[c.key] = { key: c.key, label: c.label, sum: 0, count: 0 };
          order.push(c.key);
        }
        buckets[c.key].sum += amount;
        buckets[c.key].count++;
      });
    });

    // Natural order: dates chronologically, choices as defined in the column, others as found
    let list: IBucket[] = order.map((k: string) => buckets[k]);
    if (category.TypeAsString === 'DateTime') {
      // "(Empty)" (key '') after the dates
      const dateKey: (b: IBucket) => string = (b: IBucket) => b.key || '￿';
      list.sort((a: IBucket, b: IBucket) => dateKey(a) < dateKey(b) ? -1 : dateKey(a) > dateKey(b) ? 1 : 0);
    } else if (category.Choices && category.Choices.length) {
      const rank: (b: IBucket) => number = (b: IBucket) => {
        const i: number = category.Choices.indexOf(b.key);
        return i < 0 ? category.Choices.length : i;
      };
      list.sort((a: IBucket, b: IBucket) => rank(a) - rank(b));
    }

    const measure: (b: IBucket) => number = (b: IBucket) =>
      q.aggregation === 'average' ? (b.count ? b.sum / b.count : 0) : (q.aggregation === 'sum' ? b.sum : b.count);

    list = this._limit(list, q.maxCategories, measure);
    if (q.sort === 'valueDesc') { list.sort((a: IBucket, b: IBucket) => measure(b) - measure(a)); }
    if (q.sort === 'valueAsc') { list.sort((a: IBucket, b: IBucket) => measure(a) - measure(b)); }
    if (q.sort === 'label') { list.sort((a: IBucket, b: IBucket) => a.label.localeCompare(b.label)); }

    return list.map((b: IBucket) => ({ label: b.label, value: Math.round(measure(b) * 100) / 100 }));
  }

  /** Keeps the (max - 1) largest categories in their order and adds the rest up as "Other". */
  private _limit(list: IBucket[], max: number, measure: (b: IBucket) => number): IBucket[] {
    if (!max || list.length <= max) { return list; }
    const keep: IBucket[] = list.slice().sort((a: IBucket, b: IBucket) => measure(b) - measure(a)).slice(0, max - 1);
    const other: IBucket = { key: '￿', label: this._labels.other, sum: 0, count: 0 };
    list.forEach((b: IBucket) => {
      if (keep.indexOf(b) < 0) { other.sum += b.sum; other.count += b.count; }
    });
    return list.filter((b: IBucket) => keep.indexOf(b) >= 0).concat([other]);
  }

  /** Category (or categories, for multi-value columns) of one cell. */
  private _categories(cell: any, column: IColumnInfo, grouping: DateGrouping): Array<{ key: string; label: string }> {
    const blank: { key: string; label: string } = { key: '', label: this._labels.blank };
    const one: (text: string) => { key: string; label: string } = (text: string) => text ? { key: text, label: text } : blank;
    if (cell === null || cell === undefined || cell === '') { return [blank]; }

    switch (column.TypeAsString) {
      case 'Boolean':
        return [cell === true || cell === 1 || cell === '1' ? one(this._labels.yes) : one(this._labels.no)];
      case 'DateTime':
        return [this._dateCategory(cell, grouping) || blank];
      case 'User':
      case 'Lookup':
        return [one(cell.Title)];
      case 'MultiChoice':
      case 'UserMulti':
      case 'LookupMulti':
      case 'TaxonomyFieldTypeMulti': {
        const values: any[] = multiValues(cell);
        return values.length
          ? values.map((v: any) => one(typeof v === 'string' ? v : (v.Title || labelOf(v))))
          : [blank];
      }
      default:
        return [one(labelOf(cell) || String(cell))];
    }
  }

  /** "2026-05" → "May 2026" (key sorts chronologically). */
  private _dateCategory(value: string, grouping: DateGrouping): { key: string; label: string } {
    const d: Date = new Date(value);
    if (isNaN(d.getTime())) { return undefined; }
    const y: number = d.getFullYear();
    const m: number = d.getMonth();
    if (grouping === 'year') { return { key: `${y}`, label: `${y}` }; }
    if (grouping === 'day') {
      const day: number = d.getDate();
      return { key: `${y}-${pad2(m + 1)}-${pad2(day)}`, label: `${pad2(day)} ${MONTHS[m]} ${y}` };
    }
    return { key: `${y}-${pad2(m + 1)}`, label: `${MONTHS[m]} ${y}` };
  }

  /** Every item of the list, following the server continuation (up to MAX_ITEMS). */
  private _readAll(listId: string, select: string[], expand: string[]): Promise<any[]> {
    const rows: any[] = [];
    const next: (page: IPagedItems<any>) => Promise<any[]> = (page: IPagedItems<any>) => {
      rows.push.apply(rows, page.items);
      return page.nextLink && rows.length < MAX_ITEMS ? this._rest.getPage<any>(page.nextLink).then(next) : Promise.resolve(rows);
    };
    return this._rest.getItems<any>(listId, select, { expand, top: PAGE_SIZE }).then(next);
  }
}

/** Multi-value cell: array (odata=nometadata), { results: [] } (verbose) or "a;#b" text. */
function multiValues(cell: any): any[] {
  if (Array.isArray(cell)) { return cell; }
  if (cell && Array.isArray(cell.results)) { return cell.results; }
  if (typeof cell === 'string') { return cell.split(';#').filter((s: string) => !!s); }
  return [];
}

function pad2(n: number): string { return n < 10 ? `0${n}` : `${n}`; }
