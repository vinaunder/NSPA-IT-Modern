import * as React from 'react';
import * as strings from 'NspaServicesWebPartStrings';

import styles from './NspaServices.module.scss';

/** A service card: one picked page. */
export interface IServiceItem {
  title: string;
  description: string;
  /** e.g. "View sourcing guidance"; the card shows "→" after it. */
  linkText: string;
  url: string;
}

export interface INspaServicesProps {
  /** Section heading; none when empty. */
  title: string;
  services: IServiceItem[];
  /** Shown instead of the cards (loading, error, nothing picked in edit mode). */
  message?: string;
}

/** Figma: Services module (59:716) of NSPA / Template · Branch · 1440 — heading + one card per picked page, three per row. */
export default class NspaServices extends React.Component<INspaServicesProps, {}> {
  public render(): React.ReactElement<INspaServicesProps> {
    return (
      <section className={styles.nspaServices} aria-label={this.props.title || strings.PropertyPaneDescription}>
        {this.props.title && <h2 className={styles.heading}>{this.props.title}</h2>}
        {this.props.message && <p className={styles.message}>{this.props.message}</p>}
        {!this.props.message && <ul className={styles.list}>
          {this.props.services.map((s: IServiceItem, index: number) => (
            <li className={styles.cell} key={index}>
              <div className={styles.card}>
                <div className={styles.summary}>
                  <h3 className={styles.title}>{s.title}</h3>
                  {s.description && <p className={styles.description}>{s.description}</p>}
                </div>
                <a className={styles.link} href={s.url}>
                  {`${s.linkText}  →`}
                  <span className={styles.srOnly}>{` ${s.title}`}</span>
                </a>
              </div>
            </li>
          ))}
        </ul>}
      </section>
    );
  }
}
