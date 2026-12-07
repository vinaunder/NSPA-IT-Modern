import * as React from 'react';
import { ContextualMenu, DirectionalHint, IContextualMenuItem } from 'office-ui-fabric-react/lib/ContextualMenu';
import styles from './GlobalChrome.module.scss';
import { INavLink } from '../IGlobalChromeConfig';
import { css } from '../../../common/format';

export interface IGlobalNavProps {
  networkLabel: string;
  homeUrl: string;
  links: INavLink[];
  /** Label of the mobile menu button ("Sites"). */
  mobileMenuLabel: string;
  navAriaLabel: string;
}

export interface IGlobalNavState {
  /** Key of the open menu: a link title, or "__mobile". */
  openMenu?: string;
}

const MOBILE_MENU: string = '__mobile';

function toMenuItems(links: INavLink[]): IContextualMenuItem[] {
  return links.map((link: INavLink, i: number): IContextualMenuItem => ({
    key: `${i}-${link.title}`,
    name: link.title,
    href: link.children && link.children.length ? undefined : link.url,
    subMenuProps: link.children && link.children.length ? { items: toMenuItems(link.children) } : undefined
  }));
}

/**
 * Figma: NSPA / SPFx / Global nav (9:999).
 * Simulated hub navigation: SharePoint 2019 has no hub sites, so this band
 * links the NSPA site collections from configuration.
 */
export class GlobalNav extends React.Component<IGlobalNavProps, IGlobalNavState> {
  private _menuTargets: { [key: string]: HTMLElement } = {};

  constructor(props: IGlobalNavProps) {
    super(props);
    this.state = {};
  }

  public render(): React.ReactElement<IGlobalNavProps> {
    const openLink: INavLink = this.props.links.filter((l: INavLink) => l.title === this.state.openMenu)[0];
    const menuItems: IContextualMenuItem[] = this.state.openMenu === MOBILE_MENU
      ? toMenuItems(this.props.links)
      : openLink && openLink.children ? toMenuItems(openLink.children) : [];

    return (
      <nav className={styles.globalNav} aria-label={this.props.navAriaLabel}>
        <div className={styles.inner}>
          <a className={styles.network} href={this.props.homeUrl}>{this.props.networkLabel}</a>

          <ul className={styles.navList}>
            {this.props.links.map((link: INavLink) =>
              <li key={link.title}>{this._renderLink(link)}</li>
            )}
          </ul>

          <span className={styles.mobileOnly}>
            <button type='button' className={styles.navLink}
              ref={(el: HTMLElement) => { this._menuTargets[MOBILE_MENU] = el; }}
              aria-haspopup='true' aria-expanded={this.state.openMenu === MOBILE_MENU}
              onClick={() => this._toggle(MOBILE_MENU)}>
              {this.props.mobileMenuLabel}<span className={styles.caret} aria-hidden='true'>▼</span>
            </button>
          </span>
        </div>

        {this.state.openMenu && menuItems.length > 0 &&
          <ContextualMenu
            items={menuItems}
            target={this._menuTargets[this.state.openMenu]}
            directionalHint={DirectionalHint.bottomRightEdge}
            isBeakVisible={false}
            gapSpace={8}
            shouldFocusOnMount={true}
            onDismiss={() => this.setState({ openMenu: undefined })} />}
      </nav>
    );
  }

  private _renderLink(link: INavLink): JSX.Element {
    if (link.children && link.children.length) {
      return (
        <button type='button' className={styles.navLink}
          ref={(el: HTMLElement) => { this._menuTargets[link.title] = el; }}
          aria-haspopup='true' aria-expanded={this.state.openMenu === link.title}
          onClick={() => this._toggle(link.title)}>
          {link.title}<span className={styles.caret} aria-hidden='true'>▼</span>
        </button>
      );
    }
    return <a className={css(styles.navLink)} href={link.url}>{link.title}</a>;
  }

  private _toggle(key: string): void {
    this.setState({ openMenu: this.state.openMenu === key ? undefined : key });
  }
}
