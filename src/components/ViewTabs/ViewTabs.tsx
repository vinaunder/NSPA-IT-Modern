import * as React from 'react';
import styles from './ViewTabs.module.scss';
import { css } from '../../common/format';

export interface IViewTab {
  key: string;
  text: string;
}

export interface IViewTabsProps {
  tabs: IViewTab[];
  selectedKey: string;
  onChange: (key: string) => void;
  /** Names the tab list for screen readers, e.g. "Discussion views". */
  label: string;
  /** id of the region the tabs control. */
  controls?: string;
}

/**
 * Figma: "Views / Tabs" (All topics · My topics · Unanswered). Arrow keys move between tabs
 * (roving tabindex), as in the WAI-ARIA tabs pattern.
 */
export class ViewTabs extends React.Component<IViewTabsProps, {}> {
  private _buttons: HTMLButtonElement[] = [];

  public render(): React.ReactElement<IViewTabsProps> {
    return (
      <div className={styles.tabs} role='tablist' aria-label={this.props.label}>
        {this.props.tabs.map((t: IViewTab, index: number) => {
          const selected: boolean = t.key === this.props.selectedKey;
          return (
            <button key={t.key} type='button' role='tab' ref={(b: HTMLButtonElement) => { this._buttons[index] = b; }}
              className={css(styles.tab, selected && styles.selected)} aria-selected={selected}
              aria-controls={this.props.controls} tabIndex={selected ? 0 : -1}
              onClick={() => this.props.onChange(t.key)} onKeyDown={(e: React.KeyboardEvent<HTMLButtonElement>) => this._onKeyDown(e, index)}>
              {t.text}
            </button>
          );
        })}
      </div>
    );
  }

  private _onKeyDown(e: React.KeyboardEvent<HTMLButtonElement>, index: number): void {
    const count: number = this.props.tabs.length;
    let next: number = -1;
    if (e.keyCode === 39) { next = (index + 1) % count; }          // →
    if (e.keyCode === 37) { next = (index - 1 + count) % count; }  // ←
    if (e.keyCode === 36) { next = 0; }                            // Home
    if (e.keyCode === 35) { next = count - 1; }                    // End
    if (next < 0) { return; }
    e.preventDefault();
    this.props.onChange(this.props.tabs[next].key);
    if (this._buttons[next]) { this._buttons[next].focus(); }
  }
}
