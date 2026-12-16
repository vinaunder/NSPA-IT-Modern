import * as React from 'react';
import styles from './SidebarCard.module.scss';
import { css } from '../../common/format';

export interface ISidebarCardProps {
  /** Card heading (h2); no heading when empty. */
  title?: string;
  /** Space between the heading and the content: 12 px (navigation) or 16 px (default). */
  spacing?: 'compact' | 'regular';
  /** Accessible name of the card when it is a landmark (e.g. navigation). */
  role?: string;
  ariaLabel?: string;
}

/**
 * Figma: sidebar cards of NSPA / Template · Branch · 1440 (59:776, 59:828, 59:786) —
 * white, 1 px border, 4 px radius, 20 px padding, 18 px bold heading.
 */
export class SidebarCard extends React.Component<ISidebarCardProps, {}> {
  public render(): React.ReactElement<ISidebarCardProps> {
    return (
      <section className={css(styles.card, this.props.spacing === 'compact' && styles.compact)}
        role={this.props.role} aria-label={this.props.ariaLabel}>
        {this.props.title && <h2 className={styles.title}>{this.props.title}</h2>}
        {this.props.children}
      </section>
    );
  }
}
