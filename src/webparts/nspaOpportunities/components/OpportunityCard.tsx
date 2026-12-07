import * as React from 'react';
import styles from './NspaOpportunities.module.scss';
import { IOpportunity } from '../../../models/opportunities/Opportunity';
import { formatDate } from '../../../common/format';
import { StatusBadge, Pill } from '../../../components/Pill/Pill';

export interface IOpportunityCardProps {
  item: IOpportunity;
  accentColor?: string;
  showAudience: boolean;
  viewNoticeText: string;
  closesText: string;
  closedText: string;
}

/** Figma: NSPA / Opportunity card (9:1484) — RFP / FBO / NPO. */
export class OpportunityCard extends React.Component<IOpportunityCardProps, {}> {
  public render(): React.ReactElement<IOpportunityCardProps> {
    const o: IOpportunity = this.props.item;
    const accent: React.CSSProperties = this.props.accentColor ? { color: this.props.accentColor } : undefined;
    const isClosed: boolean = o.status === 'Closed';
    return (
      <article className={styles.card}>
        <div className={styles.cardHeader}>
          <span className={styles.cardRef} style={accent}>{`${o.type}  /  ${o.reference}`}</span>
          <StatusBadge status={o.status} fixedWidth={true} />
        </div>
        <h3 className={styles.cardTitle}>{o.title}</h3>
        <p className={styles.cardMeta}>
          {`${isClosed ? this.props.closedText : this.props.closesText} ${formatDate(o.closingDate)}`}
        </p>
        {this.props.showAudience && o.audience && <Pill tone='info'>{o.audience}</Pill>}
        <a className={styles.cardLink} style={accent} href={o.url || '#'}>
          {`${this.props.viewNoticeText}  →`}
          <span className={styles.srOnly}>{`: ${o.reference} ${o.title}`}</span>
        </a>
      </article>
    );
  }
}
