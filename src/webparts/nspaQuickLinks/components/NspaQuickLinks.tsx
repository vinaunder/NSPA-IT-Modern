import * as React from 'react';
import * as strings from 'NspaQuickLinksWebPartStrings';

import styles from './NspaQuickLinks.module.scss';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { IQuickLink, QuickLinkIcon } from '../../../models/quickLinks/QuickLink';

const ICONS: { [icon: string]: string } = {
  world: require('../assets/icon-world.svg'),
  file: require('../assets/icon-file.svg'),
  brief: require('../assets/icon-brief.svg'),
  headset: require('../assets/icon-headset.svg'),
  people: require('../assets/icon-people.svg'),
  shield: require('../assets/icon-shield.svg'),
  calendar: require('../assets/icon-calendar.svg')
};

export interface INspaQuickLinksProps {
  title: string;
  links: IQuickLink[];
}

function iconOf(icon: QuickLinkIcon): string {
  return ICONS[icon] || ICONS.file;
}

/** Figma: Quick Links section (9:117) with NSPA / OOTB / Quick Links (9:459). Eight per row on desktop, two on mobile. */
export default class NspaQuickLinks extends React.Component<INspaQuickLinksProps, {}> {
  public render(): React.ReactElement<INspaQuickLinksProps> {
    return (
      <nav className={styles.nspaQuickLinks} aria-label={this.props.title || strings.PropertyPaneDescription}>
        {this.props.title && <SectionHeading title={this.props.title} />}
        <ul className={styles.list}>
          {this.props.links.map((l: IQuickLink, index: number) => (
            <li className={styles.cell} key={index}>
              <a className={styles.link} href={l.url}
                target={l.newTab ? '_blank' : undefined} rel={l.newTab ? 'noopener noreferrer' : undefined}>
                <img className={styles.icon} src={iconOf(l.icon)} alt='' role='presentation' width={18} height={18} />
                <span className={styles.text}>{l.title}</span>
                {l.newTab && <span className={styles.srOnly}>{` ${strings.OpensInNewTab}`}</span>}
              </a>
            </li>
          ))}
        </ul>
      </nav>
    );
  }
}
