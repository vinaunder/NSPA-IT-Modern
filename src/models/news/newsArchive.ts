import { INewsItem } from './NewsItem';

/**
 * News archive (web part "NSPA News archive"): free-text filter on the title and summary of the news
 * posts, and client-side pages. Site Pages "Description" is a multi-line field, which SharePoint REST
 * cannot filter, so every news post (Title + Description) is read once and filtered in the browser.
 */

/** Lower case, without accents (when the browser can remove them) and with single spaces. */
export function normalizeText(value: string): string {
  let text: string = (value || '').toLowerCase();
  const s: any = text;
  if (typeof s.normalize === 'function') {
    // "é" → "e" + combining accent (removed). IE11 has no normalize(): accents must then match exactly.
    text = s.normalize('NFD').replace(/[̀-ͯ]/g, '');
  }
  return text.replace(/\s+/g, ' ').trim();
}

/** Words of the query (empty = no filter). */
export function queryWords(query: string): string[] {
  const text: string = normalizeText(query);
  return text ? text.split(' ') : [];
}

/** True when every word of the query is in the title or the summary (any order, case and accents ignored). */
export function matchesNews(item: INewsItem, words: string[]): boolean {
  if (!words.length) { return true; }
  const haystack: string = normalizeText(`${item.title || ''} ${item.summary || ''}`);
  return words.every((w: string) => haystack.indexOf(w) >= 0);
}

export function filterNews(items: INewsItem[], query: string): INewsItem[] {
  const words: string[] = queryWords(query);
  return words.length ? (items || []).filter((n: INewsItem) => matchesNews(n, words)) : (items || []).slice();
}

export interface INewsPage {
  items: INewsItem[];
  /** 0-based page actually shown (clamped to the available pages). */
  page: number;
  pageCount: number;
  /** 1-based positions of the first / last item shown (0 when there are none). */
  start: number;
  end: number;
  total: number;
}

/** One page of `items`; page is clamped, so a shorter result after a new query never shows an empty page. */
export function pageOf(items: INewsItem[], page: number, pageSize: number): INewsPage {
  const all: INewsItem[] = items || [];
  const size: number = Math.max(1, Math.floor(pageSize) || 1);
  const pageCount: number = Math.max(1, Math.ceil(all.length / size));
  const current: number = Math.min(Math.max(0, Math.floor(page) || 0), pageCount - 1);
  const slice: INewsItem[] = all.slice(current * size, current * size + size);
  return {
    items: slice,
    page: current,
    pageCount,
    start: slice.length ? current * size + 1 : 0,
    end: slice.length ? current * size + slice.length : 0,
    total: all.length
  };
}
