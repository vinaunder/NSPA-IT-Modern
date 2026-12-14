import * as React from 'react';
import styles from './GlobalChrome.module.scss';

const searchIcon: string = require('../assets/icon-search.svg');

export interface ISearchBoxProps {
  placeholder: string;
  /** Accessible name of the search landmark and the field. */
  label: string;
  buttonLabel: string;
  /** Text already searched (?k= / ?q= of the current page), shown in the field. */
  initialQuery?: string;
  onSearch: (query: string) => void;
}

export interface ISearchBoxState {
  query: string;
}

/**
 * Figma: Search Box (9:206) of the institutional header — 320 px, subtle background, 1 px border,
 * 4 px radius, search icon and 13 px text. Enter or the icon button runs the search.
 */
export class SearchBox extends React.Component<ISearchBoxProps, ISearchBoxState> {
  private _input: HTMLInputElement;

  constructor(props: ISearchBoxProps) {
    super(props);
    this.state = { query: props.initialQuery || '' };
  }

  public render(): React.ReactElement<ISearchBoxProps> {
    return (
      <div className={styles.searchBar}>
        <div className={styles.inner}>
          <form className={styles.searchBox} role='search' aria-label={this.props.label} onSubmit={this._onSubmit}>
            <button type='submit' className={styles.searchButton} title={this.props.buttonLabel}>
              <img className={styles.searchIcon} src={searchIcon} alt={this.props.buttonLabel} width={16} height={16} />
            </button>
            <input type='search' className={styles.searchInput} value={this.state.query}
              placeholder={this.props.placeholder} aria-label={this.props.label}
              ref={(input: HTMLInputElement) => { this._input = input; }}
              onChange={(e: React.FormEvent<HTMLInputElement>) => this.setState({ query: e.currentTarget.value })} />
          </form>
        </div>
      </div>
    );
  }

  private _onSubmit = (e: React.FormEvent<HTMLFormElement>): void => {
    e.preventDefault();
    const query: string = this.state.query.trim();
    if (!query) {
      if (this._input) { this._input.focus(); }
      return;
    }
    this.props.onSearch(query);
  }
}
