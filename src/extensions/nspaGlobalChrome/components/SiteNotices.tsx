import * as React from 'react';
import styles from './GlobalChrome.module.scss';
import { css } from '../../../common/format';
import { ISiteNotice, NoticeType } from '../../../models/notices/SiteNotice';
import { canDismiss } from '../../../models/notices/noticeRules';

export interface ISiteNoticesProps {
  notices: ISiteNotice[];
  regionLabel: string;
  /** Visible label of each type, e.g. { Maintenance: 'Maintenance' }. */
  typeLabels: { [type: string]: string };
  dismissLabel: string;
  /** Default link text when the URL column has no description. */
  moreLabel: string;
  onDismiss: (notice: ISiteNotice) => void;
}

const ICONS: { [type: string]: string } = { Critical: '!', Warning: '!', Maintenance: '⚙', Information: 'i' };

const CLASSES: { [type: string]: string } = {
  Critical: styles.noticeCritical,
  Warning: styles.noticeWarning,
  Maintenance: styles.noticeMaintenance,
  Information: styles.noticeInformation
};

/**
 * Site notices at the very top of every page (NSPA Site Notices list). No Figma frame: the Governance
 * advisory band (9:328) with the status colors of the tokens. The type is written out (color is not the
 * only cue); Critical notices cannot be closed.
 */
export class SiteNotices extends React.Component<ISiteNoticesProps, {}> {
  public render(): React.ReactElement<ISiteNoticesProps> {
    if (!this.props.notices.length) { return null; }
    return (
      <div className={styles.notices} role='region' aria-label={this.props.regionLabel}>
        {this.props.notices.map((n: ISiteNotice) => this._renderNotice(n))}
      </div>
    );
  }

  private _renderNotice(n: ISiteNotice): JSX.Element {
    const type: NoticeType = n.type;
    return (
      <div key={n.id} className={css(styles.notice, CLASSES[type])}>
        <div className={styles.inner}>
          <span className={styles.noticeIcon} aria-hidden='true'>{ICONS[type] || 'i'}</span>
          <p className={styles.noticeText}>
            <strong className={styles.noticeType}>{`${this.props.typeLabels[type] || type}  ·  `}</strong>
            {n.message}
          </p>
          {n.linkUrl &&
            <a className={styles.noticeLink} href={n.linkUrl}>{`${n.linkText || this.props.moreLabel}  →`}</a>}
          {canDismiss(n) &&
            <button type='button' className={styles.noticeClose} aria-label={`${this.props.dismissLabel}: ${n.message}`}
              title={this.props.dismissLabel} onClick={() => this.props.onDismiss(n)}>×</button>}
        </div>
      </div>
    );
  }
}
