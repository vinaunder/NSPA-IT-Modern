import * as React from 'react';
import * as strings from 'NspaBranchNavigationWebPartStrings';

import styles from './NspaBranchNavigation.module.scss';
import { SidebarCard } from '../../../components/SidebarCard/SidebarCard';
import { css } from '../../../common/format';

export interface IBranchPageLink {
  title: string;
  url: string;
  /** The page being viewed: highlighted and marked aria-current. */
  current: boolean;
}

export interface INspaBranchNavigationProps {
  title: string;
  pages: IBranchPageLink[];
  /** Shown instead of the links (loading, error, nothing selected in edit mode). */
  message?: string;
}

/** Figma: Branch navigation (59:776) of NSPA / Template · Branch · 1440 — "In this branch" links, current page highlighted. */
export default class NspaBranchNavigation extends React.Component<INspaBranchNavigationProps, {}> {
  public render(): React.ReactElement<INspaBranchNavigationProps> {
    const label: string = this.props.title || strings.PropertyPaneDescription;
    return (
      <SidebarCard title={this.props.title} spacing='compact' role='navigation' ariaLabel={label}>
        {this.props.message
          ? <p className={styles.message}>{this.props.message}</p>
          : <ul className={styles.list}>
            {this.props.pages.map((page: IBranchPageLink, index: number) => (
              <li key={index}>
                <a className={css(styles.link, page.current && styles.current)} href={page.url}
                  aria-current={page.current ? 'page' : undefined}>
                  {page.title}
                </a>
              </li>
            ))}
          </ul>}
      </SidebarCard>
    );
  }
}
