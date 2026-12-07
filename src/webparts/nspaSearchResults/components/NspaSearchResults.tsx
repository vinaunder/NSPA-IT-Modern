import * as React from 'react';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaSearchResultsWebPartStrings';

import styles from './NspaSearchResults.module.scss';
import { PanelHeader } from '../../../components/PanelHeader/PanelHeader';
import { ViewTabs } from '../../../components/ViewTabs/ViewTabs';
import { SelectButton } from '../../../components/SelectButton/SelectButton';
import { Icon } from '../../../components/Icon/Icon';
import { css, format, formatDate } from '../../../common/format';
import {
  ISearchOptions, ISearchPage, ISearchResult, IHighlight, SearchScope, SearchFileType, SearchModified, SearchSort
} from '../../../models/search/SearchResult';

export interface INspaSearchResultsProps {
  eyebrow: string;
  title: string;
  description: string;
  pageSize: number;
  initialQuery: string;
  isSample: boolean;
  search: (options: ISearchOptions) => Promise<ISearchPage>;
}

export interface INspaSearchResultsState {
  /** Text in the box (searched on Enter). */
  text: string;
  options: ISearchOptions;
  page?: ISearchPage;
  loading: boolean;
  error?: string;
  showFilters: boolean;
}

interface IChoice {
  key: string;
  text: string;
}

/** Figma: NSPA / SharePoint Search Results (36:155). */
export default class NspaSearchResults extends React.Component<INspaSearchResultsProps, INspaSearchResultsState> {
  private _request: number = 0;
  private _id: string = `nspaSearch${Math.floor(Math.random() * 1e9)}`;

  constructor(props: INspaSearchResultsProps) {
    super(props);
    this.state = {
      text: props.initialQuery,
      options: { query: props.initialQuery, scope: 'all', fileType: 'any', modified: 'any', sort: 'relevance', page: 0, pageSize: props.pageSize },
      loading: false,
      showFilters: true
    };
  }

  public componentDidMount(): void { this._run(this.state.options); }

  public componentWillReceiveProps(next: INspaSearchResultsProps): void {
    // Property pane changes (page size, sample data, scope) start the search again from page 1
    if (next.pageSize !== this.props.pageSize || next.isSample !== this.props.isSample || next.search !== this.props.search) {
      this._update({ pageSize: next.pageSize, page: 0 }, next);
    }
  }

  public componentWillUnmount(): void { this._request++; }

  public render(): React.ReactElement<INspaSearchResultsProps> {
    const p: INspaSearchResultsProps = this.props;
    const s: INspaSearchResultsState = this.state;
    const o: ISearchOptions = s.options;
    return (
      <section className={styles.nspaSearchResults}>
        <PanelHeader eyebrow={p.eyebrow} title={p.title} description={p.description}>
          <form className={styles.searchBox} role='search' onSubmit={(e: React.FormEvent<HTMLFormElement>) => this._onSubmit(e)}>
            <Icon name='search' />
            <label htmlFor={`${this._id}-q`} className={styles.srOnly}>{strings.SearchLabel}</label>
            <input id={`${this._id}-q`} type='search' className={styles.input} value={s.text} placeholder={strings.SearchPlaceholder}
              onChange={(e: React.FormEvent<HTMLInputElement>) => this.setState({ text: (e.target as HTMLInputElement).value })} />
          </form>
        </PanelHeader>

        <div className={styles.viewControls}>
          <ViewTabs label={strings.ScopesLabel} controls={`${this._id}-results`} selectedKey={o.scope}
            tabs={[
              { key: 'all', text: strings.TabAll }, { key: 'files', text: strings.TabFiles },
              { key: 'sites', text: strings.TabSites }, { key: 'pages', text: strings.TabPages }
            ]}
            onChange={(key: string) => this._update({ scope: key as SearchScope, page: 0 })} />
          <button type='button' className={styles.control} aria-expanded={s.showFilters} aria-controls={`${this._id}-filters`}
            onClick={() => this.setState({ showFilters: !s.showFilters })}>
            <Icon name='filter' />
            <span>{strings.Filters}</span>
          </button>
        </div>

        <div className={styles.body}>
          {s.showFilters && this._renderFilters()}
          <div id={`${this._id}-results`} role='tabpanel' className={styles.results} aria-busy={s.loading}>
            {this._renderResults()}
          </div>
        </div>

        {this._renderPagination()}
        {p.isSample && <p className={styles.note}>{strings.SampleNote}</p>}
      </section>
    );
  }

  private _renderFilters(): JSX.Element {
    const o: ISearchOptions = this.state.options;
    return (
      <div id={`${this._id}-filters`} className={styles.filters}>
        <h3 className={styles.filtersTitle}>{strings.RefineResults}</h3>
        {this._renderRadioGroup('fileType', strings.FileType, o.fileType, [
          { key: 'any', text: strings.AnyType }, { key: 'pdf', text: strings.Pdf },
          { key: 'word', text: strings.Word }, { key: 'page', text: strings.Page }
        ], (key: string) => this._update({ fileType: key as SearchFileType, page: 0 }))}
        {this._renderRadioGroup('modified', strings.LastModified, o.modified, [
          { key: 'any', text: strings.AnyTime }, { key: 'week', text: strings.PastWeek }, { key: 'month', text: strings.PastMonth }
        ], (key: string) => this._update({ modified: key as SearchModified, page: 0 }))}
      </div>
    );
  }

  private _renderRadioGroup(name: string, legend: string, selected: string, choices: IChoice[], onChange: (key: string) => void): JSX.Element {
    return (
      <fieldset className={styles.group}>
        <legend className={styles.legend}>{legend}</legend>
        {choices.map((c: IChoice) => {
          const checked: boolean = c.key === selected;
          return (
            <label key={c.key} className={css(styles.option, checked && styles.checked)}>
              <input type='radio' className={styles.srOnly} name={`${this._id}-${name}`} value={c.key} checked={checked} aria-checked={checked}
                onChange={() => onChange(c.key)} />
              <span className={styles.radio} />
              <span>{c.text}</span>
            </label>
          );
        })}
      </fieldset>
    );
  }

  private _renderResults(): JSX.Element {
    const s: INspaSearchResultsState = this.state;
    const page: ISearchPage = s.page;
    const header: JSX.Element = (
      <div className={styles.resultsHeader}>
        <p className={styles.count} aria-live='polite'>
          {s.loading ? strings.Searching : page ? page.totalRows === 1 ? strings.ResultCountOne : format(strings.ResultCount, page.totalRows) : ''}
        </p>
        <SelectButton label={strings.SortLabel} selectedKey={s.options.sort}
          options={[{ key: 'relevance', text: strings.SortRelevance }, { key: 'newest', text: strings.SortNewest }]}
          onChange={(key: string) => this._update({ sort: key as SearchSort, page: 0 })} />
      </div>
    );
    let content: JSX.Element;
    if (s.error) {
      content = <MessageBar messageBarType={MessageBarType.error}>{`${strings.SearchError} ${s.error}`}</MessageBar>;
    } else if (!s.options.query.trim()) {
      content = <p className={styles.empty}>{strings.EnterQuery}</p>;
    } else if (page && !page.results.length && !s.loading) {
      content = <p className={styles.empty}>{strings.NoResults}</p>;
    } else if (page) {
      content = <ul className={styles.list}>{page.results.map((r: ISearchResult) => this._renderResult(r))}</ul>;
    }
    return <div>{header}{content}</div>;
  }

  private _renderResult(r: ISearchResult): JSX.Element {
    return (
      <li key={r.key} className={styles.result}>
        <span className={styles.typeIcon}><Icon name={r.kind} /></span>
        <div className={styles.details}>
          <span className={styles.type}>{r.typeLabel}</span>
          <h3 className={styles.title}><a href={r.url}>{r.title}</a></h3>
          {r.summary.length > 0 &&
            <p className={styles.summary}>
              {r.summary.map((h: IHighlight, i: number) => h.hit ? <strong key={i}>{h.text}</strong> : <span key={i}>{h.text}</span>)}
            </p>}
          <p className={styles.meta}>
            {r.location.length > 0 && <span className={styles.location}>{r.location.join('  /  ')}</span>}
            {r.modified && <span>{` · ${format(strings.Updated, formatDate(r.modified))}`}</span>}
          </p>
        </div>
      </li>
    );
  }

  private _renderPagination(): JSX.Element {
    const page: ISearchPage = this.state.page;
    const o: ISearchOptions = this.state.options;
    if (!page || !page.totalRows || this.state.error) { return null; }
    const pages: number = Math.ceil(page.totalRows / o.pageSize);
    const first: number = o.page * o.pageSize + 1;
    const last: number = Math.min(page.totalRows, first + page.results.length - 1);
    // Up to 5 page numbers around the current page
    const from: number = Math.max(0, Math.min(o.page - 2, pages - 5));
    const numbers: number[] = [];
    for (let i: number = from; i < Math.min(pages, from + 5); i++) { numbers.push(i); }
    return (
      <div className={styles.pagination}>
        <p className={styles.showing}>{format(strings.Showing, first, last, page.totalRows)}</p>
        {pages > 1 &&
          <nav aria-label={strings.PaginationLabel} className={styles.pages}>
            <button type='button' className={styles.control} disabled={o.page === 0} aria-label={strings.PreviousPage}
              title={strings.PreviousPage} onClick={() => this._update({ page: o.page - 1 })}><Icon name='chevron-left' /></button>
            {numbers.map((n: number) =>
              <button key={n} type='button' className={css(styles.pageNumber, n === o.page && styles.current)}
                aria-label={format(strings.PageLabel, n + 1)} aria-current={n === o.page ? 'page' : undefined}
                onClick={() => this._update({ page: n })}>{n + 1}</button>)}
            <button type='button' className={styles.control} disabled={o.page >= pages - 1} aria-label={strings.NextPage}
              title={strings.NextPage} onClick={() => this._update({ page: o.page + 1 })}><Icon name='chevron-right' /></button>
          </nav>}
      </div>
    );
  }

  private _onSubmit(e: React.FormEvent<HTMLFormElement>): void {
    e.preventDefault();
    this._update({ query: this.state.text.trim(), page: 0 });
  }

  private _update(change: { [key: string]: any }, props?: INspaSearchResultsProps): void {
    const options: ISearchOptions = { ...this.state.options, ...change } as ISearchOptions;
    this.setState({ options });
    this._run(options, props);
  }

  private _run(options: ISearchOptions, props?: INspaSearchResultsProps): void {
    const request: number = ++this._request;
    if (!options.query.trim()) {
      this.setState({ page: undefined, loading: false, error: undefined });
      return;
    }
    this.setState({ loading: true, error: undefined });
    (props || this.props).search(options)
      .then((page: ISearchPage) => { if (request === this._request) { this.setState({ page, loading: false }); } })
      .catch((e: Error) => { if (request === this._request) { this.setState({ page: undefined, loading: false, error: e.message }); } });
  }
}
