import * as React from 'react';
import styles from './GlobalChrome.module.scss';
import { IAdvisoryConfig } from '../IGlobalChromeConfig';

const shieldIcon: string = require('../assets/icon-shield.svg');

export interface IGovernanceAdvisoryProps {
  advisory: IAdvisoryConfig;
  regionLabel: string;
}

/** Figma: NSPA / Governance advisory (9:328). */
export class GovernanceAdvisory extends React.Component<IGovernanceAdvisoryProps, {}> {
  public render(): React.ReactElement<IGovernanceAdvisoryProps> {
    const a: IAdvisoryConfig = this.props.advisory;
    return (
      <div className={styles.advisory} role='region' aria-label={this.props.regionLabel}>
        <div className={styles.inner}>
          <img className={styles.shield} src={shieldIcon} width={18} height={18} alt='' role='presentation' />
          <p className={styles.advisoryText}>
            {a.label && <span className={styles.advisoryLabel}>{`${a.label}  ·  `}</span>}
            {a.message}
          </p>
          <a className={styles.advisoryLink} href={a.url}>
            <span className={a.mobileLinkText ? styles.desktopText : undefined}>{a.linkText}</span>
            {a.mobileLinkText && <span className={styles.mobileOnly}>{a.mobileLinkText}</span>}
            {'  →'}
          </a>
        </div>
      </div>
    );
  }
}
