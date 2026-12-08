import * as React from 'react';
import styles from './SelectButton.module.scss';
import { Icon } from '../Icon/Icon';

export interface ISelectOption {
  key: string;
  text: string;
}

export interface ISelectButtonProps {
  options: ISelectOption[];
  selectedKey: string;
  onChange: (key: string) => void;
  /** Accessible name, e.g. "Sort by". */
  label: string;
}

/** Figma: "Latest activity ⌄" / "Relevance ⌄" / "Month ⌄" — a native select styled as the NSPA control. */
export class SelectButton extends React.Component<ISelectButtonProps, {}> {
  public render(): React.ReactElement<ISelectButtonProps> {
    return (
      <span className={styles.wrapper}>
        <select className={styles.select} value={this.props.selectedKey} aria-label={this.props.label}
          onChange={(e: React.FormEvent<HTMLSelectElement>) => this.props.onChange((e.target as HTMLSelectElement).value)}>
          {this.props.options.map((o: ISelectOption) =>
            <option key={o.key} value={o.key} aria-selected={o.key === this.props.selectedKey}>{o.text}</option>)}
        </select>
        <span className={styles.chevron}><Icon name='chevron-down' /></span>
      </span>
    );
  }
}
