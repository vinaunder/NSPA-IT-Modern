import * as React from 'react';
import styles from './PanelHeader.module.scss';
import { ActionButton } from '../ActionButton/ActionButton';

export interface IPanelHeaderProps {
  /** e.g. "Events & schedule" (uppercase via CSS). */
  eyebrow?: string;
  title?: string;
  description?: string;
  actionText?: string;
  /** The action is a link (actionUrl) or a button (onAction); hidden without either. */
  actionUrl?: string;
  onAction?: () => void;
  /** 1 px divider inside the bottom padding (NSPA / Calendar). */
  divider?: boolean;
}

/**
 * Figma: "Header / Title and action" of NSPA / Calendar, Search, Discussion List and Announcements List.
 * Children (e.g. the search box) go under the title, 16 px apart.
 */
export class PanelHeader extends React.Component<IPanelHeaderProps, {}> {
  public render(): React.ReactElement<IPanelHeaderProps> {
    const p: IPanelHeaderProps = this.props;
    const hasAction: boolean = !!(p.actionText && (p.actionUrl || p.onAction));
    if (!p.eyebrow && !p.title && !p.description && !hasAction && !this.props.children) { return null; }
    return (
      <div className={styles.header}>
        <div className={styles.titleRow}>
          <div className={styles.heading}>
            {p.eyebrow && <p className={styles.eyebrow}>{p.eyebrow}</p>}
            {p.title && <h2 className={styles.title}>{p.title}</h2>}
            {p.description && <p className={styles.description}>{p.description}</p>}
          </div>
          {hasAction && <div className={styles.action}><ActionButton href={p.actionUrl} onClick={p.onAction}>{p.actionText}</ActionButton></div>}
        </div>
        {this.props.children && <div className={styles.extra}>{this.props.children}</div>}
        {p.divider && <div className={styles.divider} />}
      </div>
    );
  }
}
