import * as React from 'react';
import { Spinner, SpinnerSize } from 'office-ui-fabric-react/lib/Spinner';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaCommonStrings';
import styles from './DataLoader.module.scss';

export interface IDataLoaderProps {
  /** Loads the items (usually ListRepository.getItems). A new function reloads. */
  load: () => Promise<any[]>;
  /** Renders the loaded items. */
  render: (items: any[]) => React.ReactElement<any>;
  /** Shows the "sample data" note under the content. */
  isMock: boolean;
}

export interface IDataLoaderState {
  items?: any[];
  error?: string;
}

/**
 * Loading / error / empty / mock states shared by the web parts that read a list.
 * (React 15 + TypeScript 2.4: no generic JSX, so items are typed by the caller's render.)
 */
export class DataLoader extends React.Component<IDataLoaderProps, IDataLoaderState> {
  private _request: number = 0;

  constructor(props: IDataLoaderProps) {
    super(props);
    this.state = {};
  }

  public componentDidMount(): void { this._load(this.props); }

  public componentWillReceiveProps(next: IDataLoaderProps): void {
    if (next.load !== this.props.load) { this._load(next); }
  }

  public componentWillUnmount(): void { this._request++; }

  public render(): React.ReactElement<IDataLoaderProps> {
    const s: IDataLoaderState = this.state;
    let content: React.ReactElement<any>;
    if (s.error) {
      content = <MessageBar messageBarType={MessageBarType.error}>{`${strings.LoadError} ${s.error}`}</MessageBar>;
    } else if (!s.items) {
      content = <Spinner size={SpinnerSize.medium} label={strings.Loading} />;
    } else if (!s.items.length) {
      content = <p className={styles.note}>{strings.Empty}</p>;
    } else {
      content = this.props.render(s.items);
    }
    return (
      <div className={styles.dataLoader}>
        {content}
        {this.props.isMock && <p className={styles.note}>{strings.MockDataNote}</p>}
      </div>
    );
  }

  private _load(props: IDataLoaderProps): void {
    const request: number = ++this._request;
    // Reloads keep the current items on screen (and the component mounted: open panels, tabs) until the new ones arrive
    this.setState({ error: undefined });
    props.load()
      .then((items: any[]) => { if (request === this._request) { this.setState({ items: items || [] }); } })
      .catch((e: Error) => { if (request === this._request) { this.setState({ error: e.message }); } });
  }
}
