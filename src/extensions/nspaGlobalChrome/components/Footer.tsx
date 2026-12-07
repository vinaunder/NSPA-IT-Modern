import * as React from 'react';
import styles from './GlobalChrome.module.scss';
import { IFooterConfig, INavLink } from '../IGlobalChromeConfig';

export interface IFooterProps {
  footer: IFooterConfig;
  linksAriaLabel: string;
}

/**
 * Figma: NSPA / OOTB / Footer (9:535). SharePoint 2019 / SE modern pages have no
 * native footer, so it is rendered in the Bottom placeholder.
 */
export class Footer extends React.Component<IFooterProps, {}> {
  public render(): React.ReactElement<IFooterProps> {
    const f: IFooterConfig = this.props.footer;
    return (
      <footer className={styles.footer}>
        <div className={styles.inner}>
          <div className={styles.footerColumn}>
            <div className={styles.organisation}>{f.organisation}</div>
            <div className={styles.location}>{f.location}</div>
          </div>
          <div className={styles.footerColumn}>
            <div className={styles.office}>{f.office}</div>
            <nav aria-label={this.props.linksAriaLabel}>
              <ul className={styles.footerLinks}>
                {f.links.map((l: INavLink) => <li key={l.title}><a href={l.url}>{l.title}</a></li>)}
              </ul>
            </nav>
            {f.note && <div className={styles.note}>{f.note}</div>}
          </div>
        </div>
      </footer>
    );
  }
}
