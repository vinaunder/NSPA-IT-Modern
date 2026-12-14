import * as React from 'react';
import * as strings from 'NspaNewsArchiveWebPartStrings';
import * as common from 'NspaCommonStrings';

import styles from './NspaNewsArchive.module.scss';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { NewsCard } from '../../../components/NewsCard/NewsCard';
import { format, formatNumber } from '../../../common/format';
import { INewsItem } from '../../../models/news/NewsItem';
import { INewsPage, filterNews, pageOf } from '../../../models/news/newsArchive';

export interface INspaNewsArchiveProps {
  eyebrow: string;
  title: string;
  pageSize: number;
  /** Every news post, newest first. */
  items: INewsItem[];
}

export interface INspaNewsArchiveState {
  query: string;
  /** 0-based. */
  page: number;
}

/**
 * News archive: search box (title + summary), result count, News cards (Figma 9:481) and
 * Pagination (Figma 9:752, as in the NSPA grids). Filtering and pages are client-side (newsArchive.ts).
 */
export default class NspaNewsArchive extends React.Component<INspaNewsArchiveProps, INspaNewsArchiveState> {
  private _id: string = `nspaNewsArchive${Math.floor(Math.random() * 1e9)}`;
  private _results: HTMLElement;

  constructor(props: INspaNewsArchiveProps) {
    super(props);
    this.state = { query: '', page: 0 };
  }

  public componentWillReceiveProps(next: INspaNewsArchiveProps): void {
    // New list or page size: back to the first page
    if (next.items !== this.props.items || next.pageSize !== this.props.pageSize) { this.setState({ page: 0 }); }
  }

  public render(): React.ReactElement<INspaNewsArchiveProps> {
    const p: INspaNewsArchiveProps = this.props;
    const query: string = this.state.query;
    const filtered: INewsItem[] = filterNews(p.items, query);
    const page: INewsPage = pageOf(filtered, this.state.page, p.pageSize);
    return (
      <section className={styles.nspaNewsArchive}>
        {p.title && <SectionHeading eyebrow={p.eyebrow} title={p.title} />}

        <form className={styles.searchBox} role='search' onSubmit={(e: React.FormEvent<HTMLFormElement>) => e.preventDefault()}>
          <span className={styles.searchIcon} aria-hidden='true'>⌕</span>
          <label htmlFor={`${this._id}-q`} className={styles.srOnly}>{strings.SearchLabel}</label>
          <input id={`${this._id}-q`} type='search' className={styles.input} value={query} placeholder={strings.SearchPlaceholder}
            aria-controls={`${this._id}-results`} autoComplete='off'
            onChange={(e: React.FormEvent<HTMLInputElement>) => this.setState({ query: e.currentTarget.value, page: 0 })} />
          {query &&
            <button type='button' className={styles.clear} aria-label={strings.ClearSearch} title={strings.ClearSearch}
              onClick={() => this._clear()}>×</button>}
        </form>

        <p className={styles.count} aria-live='polite'>{this._countText(filtered.length, query)}</p>

        <div id={`${this._id}-results`} ref={(el: HTMLElement) => { this._results = el; }} tabIndex={-1} className={styles.results}>
          {page.items.length > 0 &&
            <ul className={styles.grid}>
              {page.items.map((n: INewsItem) => <li className={styles.cell} key={n.id}><NewsCard item={n} showSummary={true} /></li>)}
            </ul>}
        </div>

        {page.pageCount > 1 && this._renderPagination(page)}
      </section>
    );
  }

  private _countText(count: number, query: string): string {
    if (!count) { return query.trim() ? format(strings.NoResults, query.trim()) : strings.NoNews; }
    return count === 1 ? strings.ResultCountOne : format(strings.ResultCount, formatNumber(count));
  }

  /** Figma: Pagination (9:752): "13–24 of 87", page x of y, Previous / Next. */
  private _renderPagination(page: INewsPage): JSX.Element {
    return (
      <nav className={styles.pagination} aria-label={strings.PaginationLabel}>
        <span className={styles.pageSummary}>{format(common.GridPageSummary, page.start, page.end, formatNumber(page.total))}</span>
        <span className={styles.pageButtons}>
          <button type='button' className={styles.textButton} disabled={page.page === 0}
            onClick={() => this._goTo(page.page - 1)}>{`‹ ${common.GridPrevious}`}</button>
          <span className={styles.pageNumber} aria-live='polite'>{format(strings.PageLabel, page.page + 1, page.pageCount)}</span>
          <button type='button' className={styles.textButton} disabled={page.page >= page.pageCount - 1}
            onClick={() => this._goTo(page.page + 1)}>{`${common.GridNext} ›`}</button>
        </span>
      </nav>
    );
  }

  /** New page: back to the top of the results, with the focus there for keyboard and screen reader users. */
  private _goTo(page: number): void {
    this.setState({ page }, () => {
      if (!this._results) { return; }
      if (this._results.scrollIntoView) { this._results.scrollIntoView(); }
      this._results.focus();
    });
  }

  private _clear(): void {
    this.setState({ query: '', page: 0 });
    const input: HTMLElement = document.getElementById(`${this._id}-q`);
    if (input) { input.focus(); }
  }
}
