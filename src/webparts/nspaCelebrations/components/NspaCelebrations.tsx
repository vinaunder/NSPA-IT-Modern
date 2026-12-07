import * as React from 'react';
import { Spinner, SpinnerSize } from 'office-ui-fabric-react/lib/Spinner';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaCelebrationsWebPartStrings';
import styles from './NspaCelebrations.module.scss';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { css } from '../../../common/format';

import { ICelebration, CelebrationType } from '../../../models/celebrations/Celebration';

export interface INspaCelebrationsProps {
  title: string;
  isSample: boolean;
  instanceId: string;
  loadItems: () => Promise<ICelebration[]>;
}

export interface INspaCelebrationsState {
  items: ICelebration[];
  selected: number;
  loading: boolean;
  error?: string;
}

const TABS: Array<{ type: CelebrationType; label: string }> = [
  { type: 'Birthday', label: strings.Birthdays },
  { type: 'Anniversary', label: strings.WorkAnniversaries },
  { type: 'Newcomer', label: strings.Newcomers },
  { type: 'Award', label: strings.Awards }
];

/**
 * Figma: NSPA / SPFx / Celebrations & recognition (9:1291) — four explicit tab states.
 * WAI-ARIA tabs pattern: arrow keys move between tabs, Home/End jump.
 */
export default class NspaCelebrations extends React.Component<INspaCelebrationsProps, INspaCelebrationsState> {
  private _tabs: HTMLButtonElement[] = [];

  constructor(props: INspaCelebrationsProps) {
    super(props);
    this.state = { items: [], selected: 0, loading: true };
  }

  public componentDidMount(): void { this._load(this.props); }

  public componentWillReceiveProps(next: INspaCelebrationsProps): void {
    if (next.loadItems !== this.props.loadItems) { this._load(next); }
  }

  public render(): React.ReactElement<INspaCelebrationsProps> {
    const s: INspaCelebrationsState = this.state;
    const id: string = this.props.instanceId;
    const tab: { type: CelebrationType; label: string } = TABS[s.selected];
    const items: ICelebration[] = s.items.filter((c: ICelebration) => c.type === tab.type);
    return (
      <section className={styles.nspaCelebrations}>
        {this.props.title && <SectionHeading title={this.props.title} level={3} />}
        <div className={styles.card}>
          <div className={styles.tabs} role='tablist' aria-label={strings.TabsLabel} onKeyDown={(e: React.KeyboardEvent<HTMLDivElement>) => this._onKeyDown(e)}>
            {TABS.map((t: { type: CelebrationType; label: string }, i: number) =>
              <button key={t.type} type='button' role='tab' id={`${id}-tab${i}`}
                ref={(el: HTMLButtonElement) => { this._tabs[i] = el; }}
                className={css(styles.tab, i === s.selected && styles.selected)}
                aria-selected={i === s.selected} aria-controls={`${id}-panel`} tabIndex={i === s.selected ? 0 : -1}
                onClick={() => this.setState({ selected: i })}>
                {t.label}
              </button>)}
          </div>
          <div id={`${id}-panel`} role='tabpanel' aria-labelledby={`${id}-tab${s.selected}`} className={styles.panel}>
            {s.loading && <Spinner size={SpinnerSize.small} label={strings.Loading} />}
            {s.error && <MessageBar messageBarType={MessageBarType.error}>{`${strings.LoadError} ${s.error}`}</MessageBar>}
            {!s.loading && !s.error && !items.length && <p className={styles.subtitle}>{strings.Empty}</p>}
            {items.map((c: ICelebration, i: number) =>
              <div key={i} className={styles.entry}>
                <p className={styles.entryTitle}>{c.title}</p>
                <p className={styles.subtitle}>{c.subtitle}</p>
              </div>)}
          </div>
        </div>
        {this.props.isSample && <p className={styles.note}>{strings.SampleDataNote}</p>}
      </section>
    );
  }

  private _onKeyDown(e: React.KeyboardEvent<HTMLDivElement>): void {
    const last: number = TABS.length - 1;
    let next: number;
    switch (e.key) {
      case 'ArrowRight': case 'Right': next = this.state.selected === last ? 0 : this.state.selected + 1; break;
      case 'ArrowLeft': case 'Left': next = this.state.selected === 0 ? last : this.state.selected - 1; break;
      case 'Home': next = 0; break;
      case 'End': next = last; break;
      default: return;
    }
    e.preventDefault();
    this.setState({ selected: next }, () => { if (this._tabs[next]) { this._tabs[next].focus(); } });
  }

  private _load(props: INspaCelebrationsProps): void {
    this.setState({ loading: true, error: undefined });
    props.loadItems()
      .then((items: ICelebration[]) => this.setState({ items, loading: false }))
      .catch((e: Error) => this.setState({ loading: false, error: e.message }));
  }
}
