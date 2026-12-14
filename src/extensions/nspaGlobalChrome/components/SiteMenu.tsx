import * as React from 'react';
import styles from './GlobalChrome.module.scss';
import { IMenuNode } from '../../../models/navigation/MenuNode';

const downIcon: string = require('../assets/icon-menu-down.svg');
const downIconMobile: string = require('../assets/icon-menu-down-mobile.svg');
const menuIcon: string = require('../assets/icon-menu.svg');

export interface ISiteMenuProps {
  /** SharePoint global navigation: categories and their links. */
  nodes: IMenuNode[];
  /** Accessible name of the navigation landmark, e.g. "Site menu". */
  ariaLabel: string;
  /** Mobile toggle text (Figma 9:314), e.g. "Explore the intranet". */
  mobileLabel: string;
}

export interface ISiteMenuState {
  open: boolean;
}

let menuCount: number = 0;

/**
 * Figma: Mega menu (9:317). Desktop: dark bar with the categories (13/18 bold, chevron); a category with
 * links opens the panel with one column per category (heading 14/19 bold, links 12/16 soft). Mobile: one
 * "Explore the intranet" toggle that opens the same columns stacked. Escape or a click outside closes it.
 */
export class SiteMenu extends React.Component<ISiteMenuProps, ISiteMenuState> {
  private _root: HTMLElement;
  private _panelId: string = 'nspa-site-menu-' + (++menuCount);

  constructor(props: ISiteMenuProps) {
    super(props);
    this.state = { open: false };
  }

  public componentDidMount(): void {
    document.addEventListener('mousedown', this._onDocumentClick, true);
    document.addEventListener('touchstart', this._onDocumentClick, true);
  }

  public componentWillUnmount(): void {
    document.removeEventListener('mousedown', this._onDocumentClick, true);
    document.removeEventListener('touchstart', this._onDocumentClick, true);
  }

  public render(): React.ReactElement<ISiteMenuProps> {
    const nodes: IMenuNode[] = this.props.nodes || [];
    if (!nodes.length) { return null; }
    const open: boolean = this.state.open;
    const openClass: string = open ? ' ' + styles.menuOpen : '';

    return (
      <nav className={styles.siteMenu + openClass} aria-label={this.props.ariaLabel} onKeyDown={this._onKeyDown}
        ref={(el: HTMLElement) => { this._root = el; }}>
        <div className={styles.inner}>
          <button type='button' className={styles.menuToggle} aria-expanded={open} aria-controls={this._panelId}
            onClick={this._toggle}>
            <img className={styles.menuToggleIcon} src={menuIcon} alt='' role='presentation' width={16} height={16} />
            <span className={styles.menuToggleLabel}>{this.props.mobileLabel}</span>
            <img className={styles.menuChevronMobile} src={downIconMobile} alt='' role='presentation' width={14} height={14} />
          </button>

          <ul className={styles.menuCategories}>
            {nodes.map((node: IMenuNode, i: number) =>
              <li key={i}>
                {node.children.length
                  ? <button type='button' className={styles.menuCategory} aria-expanded={open}
                    aria-controls={this._panelId} onClick={this._toggle}>
                    <span>{node.title}</span>
                    <img className={styles.menuChevron} src={downIcon} alt='' role='presentation' width={12} height={12} />
                  </button>
                  : <a className={styles.menuCategory} href={node.url || undefined}>{node.title}</a>}
              </li>)}
          </ul>

          {open &&
            <div id={this._panelId} className={styles.menuPanel}>
              {nodes.map((node: IMenuNode, i: number) =>
                <div key={i} className={styles.menuColumn}>
                  {node.url
                    ? <a className={styles.menuHeading} href={node.url}>{node.title}</a>
                    : <span className={styles.menuHeading}>{node.title}</span>}
                  {node.children.length > 0 &&
                    <ul className={styles.menuLinks}>
                      {node.children.map((child: IMenuNode, j: number) =>
                        <li key={j}>
                          {child.url
                            ? <a className={styles.menuLink} href={child.url}>{child.title}</a>
                            : <span className={styles.menuLink}>{child.title}</span>}
                        </li>)}
                    </ul>}
                </div>)}
            </div>}
        </div>
      </nav>
    );
  }

  private _toggle = (): void => {
    this.setState({ open: !this.state.open });
  }

  private _onKeyDown = (e: React.KeyboardEvent<HTMLElement>): void => {
    if (this.state.open && (e.key === 'Escape' || e.key === 'Esc')) {
      this.setState({ open: false });
    }
  }

  private _onDocumentClick = (e: Event): void => {
    if (this.state.open && this._root && !this._root.contains(e.target as Node)) {
      this.setState({ open: false });
    }
  }
}
