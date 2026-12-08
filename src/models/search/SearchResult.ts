import { ISearchRequest } from '../../common/SpRestService';

/**
 * SharePoint Search results — web part "NSPA Search results" (Figma NSPA / SharePoint Search Results 36:155).
 * Not a list: the data comes from GET /_api/search/query (SharePoint Server 2019 / SE).
 * The tabs and the "Refine results" options become KQL restrictions on the query.
 */

export type SearchScope = 'all' | 'files' | 'sites' | 'pages';
export type SearchFileType = 'any' | 'pdf' | 'word' | 'page';
export type SearchModified = 'any' | 'week' | 'month';
export type SearchSort = 'relevance' | 'newest';

export interface ISearchOptions {
  query: string;
  scope: SearchScope;
  fileType: SearchFileType;
  modified: SearchModified;
  sort: SearchSort;
  /** 0-based. */
  page: number;
  pageSize: number;
  /** Absolute URL to restrict the search to (empty = everything the user can see). */
  siteUrl?: string;
}

export interface ISearchResult {
  /** Path (unique per result). */
  key: string;
  title: string;
  url: string;
  /** "PDF", "WORD", "PAGE", "SITE"… */
  typeLabel: string;
  /** Icon of the result type box. */
  kind: 'doc' | 'page';
  /** Text with the matched terms marked (HitHighlightedSummary). */
  summary: IHighlight[];
  /** "Procurement / Supplier guidance" */
  location: string[];
  /** ISO date. */
  modified: string;
}

export interface IHighlight {
  text: string;
  hit: boolean;
}

export interface ISearchPage {
  totalRows: number;
  results: ISearchResult[];
}

export const SEARCH_PROPERTIES: string[] = [
  'Title', 'Path', 'HitHighlightedSummary', 'FileExtension', 'FileType', 'LastModifiedTime', 'SiteTitle', 'ParentLink',
  'IsDocument', 'contentclass'
];

const SCOPE_KQL: { [scope: string]: string } = {
  files: 'IsDocument:1',
  sites: '(contentclass:STS_Site OR contentclass:STS_Web)',
  pages: 'FileExtension:aspx'
};

const FILE_TYPE_KQL: { [type: string]: string } = {
  pdf: 'FileExtension:pdf',
  word: '(FileExtension:docx OR FileExtension:doc)',
  page: 'FileExtension:aspx'
};

function isoDay(d: Date): string {
  const pad: (n: number) => string = (n: number) => n < 10 ? `0${n}` : `${n}`;
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}

/** Earliest modified date for the "Last modified" option (undefined = any time). */
export function modifiedSince(modified: SearchModified, now: Date): Date {
  if (modified === 'any') { return undefined; }
  const d: Date = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  d.setDate(d.getDate() - (modified === 'week' ? 7 : 30));
  return d;
}

/** The search request for the options: the user's text AND the tab/refiner restrictions. */
export function buildSearchRequest(o: ISearchOptions, now: Date): ISearchRequest {
  const parts: string[] = [`(${o.query})`];
  if (SCOPE_KQL[o.scope]) { parts.push(SCOPE_KQL[o.scope]); }
  if (FILE_TYPE_KQL[o.fileType]) { parts.push(FILE_TYPE_KQL[o.fileType]); }
  const since: Date = modifiedSince(o.modified, now);
  if (since) { parts.push(`LastModifiedTime>=${isoDay(since)}`); }
  if (o.siteUrl) { parts.push(`Path:"${o.siteUrl.replace(/"/g, '')}"`); }
  return {
    queryText: parts.join(' '),
    selectProperties: SEARCH_PROPERTIES,
    startRow: o.page * o.pageSize,
    rowLimit: o.pageSize,
    sortList: o.sort === 'newest' ? 'LastModifiedTime:descending' : undefined
  };
}

function decodeEntities(text: string): string {
  return text.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, '\'').replace(/&amp;/g, '&');
}

/**
 * HitHighlightedSummary ("A <c0>supplier</c0> guide <ddd/>") → text runs; matched terms have hit = true.
 * Never rendered as HTML: other tags are dropped.
 */
export function parseHighlights(summary: string): IHighlight[] {
  if (!summary) { return []; }
  const runs: IHighlight[] = [];
  summary.replace(/<ddd\/>/g, ' … ').split(/<\/?c0>/).forEach((part: string, i: number) => {
    const text: string = decodeEntities(part.replace(/<[^>]*>/g, '')).replace(/\s+/g, ' ');
    if (text) { runs.push({ text, hit: i % 2 === 1 }); }
  });
  return runs;
}

const TYPE_LABELS: { [ext: string]: string } = {
  pdf: 'PDF', doc: 'WORD', docx: 'WORD', xls: 'EXCEL', xlsx: 'EXCEL', ppt: 'POWERPOINT', pptx: 'POWERPOINT', aspx: 'PAGE'
};

/** Last folder of ParentLink, skipping list form pages (…/Forms/AllItems.aspx). */
function folderOf(parentLink: string): string {
  if (!parentLink) { return ''; }
  const segments: string[] = parentLink.split('?')[0].split('/').filter((s: string) => !!s && !/\.aspx$/i.test(s) && s !== 'Forms');
  const last: string = segments.length > 3 ? segments[segments.length - 1] : ''; // skip "https:", host
  try { return decodeURIComponent(last); } catch (e) { return last; }
}

export function fromSearchRow(row: { [property: string]: string }): ISearchResult {
  const ext: string = (row.FileExtension || row.FileType || '').toLowerCase();
  const contentClass: string = row.contentclass || '';
  const isSite: boolean = contentClass === 'STS_Site' || contentClass === 'STS_Web';
  const typeLabel: string = isSite ? 'SITE' : TYPE_LABELS[ext] || (ext ? ext.toUpperCase() : 'ITEM');
  const folder: string = isSite ? '' : folderOf(row.ParentLink);
  return {
    key: row.Path,
    title: row.Title || row.Path,
    url: row.Path,
    typeLabel,
    kind: isSite || ext === 'aspx' ? 'page' : 'doc',
    summary: parseHighlights(row.HitHighlightedSummary),
    location: [row.SiteTitle, folder].filter((x: string, i: number, all: string[]) => !!x && all.indexOf(x) === i),
    modified: row.LastModifiedTime
  };
}
