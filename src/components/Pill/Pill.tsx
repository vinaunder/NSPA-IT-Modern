import * as React from 'react';
import styles from './Pill.module.scss';
import { css } from '../../common/format';
import { OpportunityStatus } from '../../models/opportunities/Opportunity';

export type PillTone = 'info' | 'success' | 'pending' | 'closed' | 'danger' | 'solid';

export interface IPillProps {
  tone?: PillTone;
  className?: string;
  /** Renders a <button> instead of a <span>. */
  onClick?: () => void;
  ariaLabel?: string;
  ariaPressed?: boolean;
}

/** Small rounded label. Figma: bluewash chip / status badge. */
export class Pill extends React.Component<IPillProps, {}> {
  public render(): React.ReactElement<IPillProps> {
    const className: string = css(styles.pill, styles[this.props.tone || 'info'], this.props.className);
    if (this.props.onClick) {
      return (
        <button type='button' className={className} onClick={this.props.onClick}
          aria-label={this.props.ariaLabel} aria-pressed={this.props.ariaPressed}>
          {this.props.children}
        </button>
      );
    }
    return <span className={className}>{this.props.children}</span>;
  }
}

const STATUS_TONE: { [status: string]: PillTone } = {
  Active: 'success',
  Pending: 'pending',
  Closed: 'closed',
  Overdue: 'danger'
};

export interface IStatusBadgeProps {
  status: OpportunityStatus | string;
  /** Keeps the 92 px width from the component library. */
  fixedWidth?: boolean;
}

/** Figma: NSPA / Status badge (9:347). The status is always written as text. */
export class StatusBadge extends React.Component<IStatusBadgeProps, {}> {
  public render(): React.ReactElement<IStatusBadgeProps> {
    return (
      <Pill tone={STATUS_TONE[this.props.status] || 'closed'} className={this.props.fixedWidth ? styles.badge : undefined}>
        {this.props.status}
      </Pill>
    );
  }
}
