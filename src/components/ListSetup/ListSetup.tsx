import * as React from 'react';
import { Spinner, SpinnerSize } from 'office-ui-fabric-react/lib/Spinner';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaCommonStrings';
import styles from './ListSetup.module.scss';
import { ActionButton } from '../ActionButton/ActionButton';
import { IListInfo } from '../../common/SpRestService';

export interface IListSetupProps {
  /** Web part name, e.g. "NSPA FAQ accordion". */
  webPartTitle: string;
  /** Title of the list the model expects, e.g. "FAQ". */
  listTitle: string;
  /** Where it is expected, e.g. /sites/procurement/Lists/FAQ */
  listUrl: string;
  /** "NspaAnswer (Note)*, NspaSortOrder (Number)" */
  columns: string;
  /** Current user may create lists in this site (ManageLists). */
  canCreate: boolean;
  /** Resolves the existing list, or undefined when it does not exist. */
  findList: () => Promise<IListInfo>;
  /** Creates the list and its columns; reports each step. */
  createList: (onProgress: (step: string) => void) => Promise<IListInfo>;
  onConnect: (list: IListInfo) => void;
  onUseMock: () => void;
}

export interface IListSetupState {
  checking: boolean;
  existing?: IListInfo;
  creating: boolean;
  step?: string;
  error?: string;
}

/**
 * Shown in edit mode while a web part has no data source: checks whether the
 * model's list exists and offers to connect to it, create it, or use the mock.
 */
export class ListSetup extends React.Component<IListSetupProps, IListSetupState> {
  private _mounted: boolean = false;

  constructor(props: IListSetupProps) {
    super(props);
    this.state = { checking: true, creating: false };
  }

  public componentDidMount(): void {
    this._mounted = true;
    this.props.findList()
      .then((existing: IListInfo) => this._set({ checking: false, existing }))
      .catch((e: Error) => this._set({ checking: false, error: e.message }));
  }

  public componentWillUnmount(): void { this._mounted = false; }

  public render(): React.ReactElement<IListSetupProps> {
    const p: IListSetupProps = this.props;
    const s: IListSetupState = this.state;
    return (
      <section className={styles.listSetup} aria-busy={s.checking || s.creating}>
        <p className={styles.eyebrow}>{strings.SetupEyebrow}</p>
        <h2 className={styles.title}>{p.webPartTitle}</h2>

        {s.checking && <Spinner size={SpinnerSize.small} label={strings.SetupChecking.replace('{0}', p.listTitle)} />}

        {!s.checking && s.existing &&
          <p className={styles.text}>{strings.SetupListFound.replace('{0}', s.existing.Title)}</p>}

        {!s.checking && !s.existing &&
          <div>
            <p className={styles.text}>{strings.SetupListMissing.replace('{0}', p.listTitle)}</p>
            <p className={styles.detail}><span className={styles.label}>{strings.SetupLocation}</span> {p.listUrl}</p>
            {p.columns && <p className={styles.detail}><span className={styles.label}>{strings.SetupColumns}</span> {p.columns}</p>}
          </div>}

        {s.creating && <Spinner size={SpinnerSize.small} label={strings.SetupCreating.replace('{0}', s.step || p.listTitle)} />}
        {s.error && <MessageBar messageBarType={MessageBarType.error}>{s.error}</MessageBar>}
        {!s.checking && !s.existing && !p.canCreate &&
          <MessageBar messageBarType={MessageBarType.warning}>{strings.SetupNoPermission}</MessageBar>}

        {!s.checking &&
          <div className={styles.actions}>
            {s.existing
              ? <ActionButton onClick={() => p.onConnect(s.existing)}>{strings.SetupUseList}</ActionButton>
              : <ActionButton onClick={() => this._create()} disabled={!p.canCreate || s.creating}>{strings.SetupCreateList}</ActionButton>}
            <ActionButton variant='subtle' onClick={() => p.onUseMock()} disabled={s.creating}>{strings.SetupUseMock}</ActionButton>
          </div>}

        <p className={styles.hint}>{strings.SetupHint}</p>
      </section>
    );
  }

  private _create(): void {
    this.setState({ creating: true, error: undefined });
    this.props.createList((step: string) => this._set({ step }))
      .then((list: IListInfo) => { this._set({ creating: false }); this.props.onConnect(list); })
      .catch((e: Error) => this._set({ creating: false, error: `${strings.SetupCreateError} ${e.message}` }));
  }

  private _set(state: Partial<IListSetupState>): void {
    if (this._mounted) { this.setState(state as IListSetupState); }
  }
}
