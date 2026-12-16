import * as React from 'react';
import * as ReactDom from 'react-dom';
import { override } from '@microsoft/decorators';
import { Environment, EnvironmentType, Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';

import * as strings from 'NspaGlobalChromeApplicationCustomizerStrings';
import { IGlobalChromeConfig, INoticesConfig, menuWebUrl, mergeConfig, navigationWebUrls, searchResultsUrl } from './IGlobalChromeConfig';
import { NavigationService, GlobalNavigationService } from './NavigationService';
import { IMenuNode } from '../../models/navigation/MenuNode';
import { topNavigationMock } from '../../mocks/topNavigation.mock';
import { HeaderLayer } from './components/HeaderLayer';
import { SiteMenu } from './components/SiteMenu';
import { INavigationItem, INavLink, toNavLinks } from '../../models/navigation/NavigationLink';
import { GlobalNav } from './components/GlobalNav';
import { GovernanceAdvisory } from './components/GovernanceAdvisory';
import { Footer } from './components/Footer';
import { SearchBox } from './components/SearchBox';
import { SiteNotices } from './components/SiteNotices';
import { NoticeService } from './NoticeService';
import { ISiteNotice } from '../../models/notices/SiteNotice';
import { dismissKey, visibleNotices } from '../../models/notices/noticeRules';
import styles from './components/GlobalChrome.module.scss';
import { ISiteScopeProperties, claimCustomizer, releaseCustomizer, syncSiteCustomizer } from '../../common/siteCustomizer';

const LOG_SOURCE: string = 'NspaGlobalChromeApplicationCustomizer';

/**
 * ClientSideComponentProperties. See IGlobalChromeConfig for the shape and
 * sharepoint/assets/elements.xml for the deployed defaults.
 */
export interface INspaGlobalChromeApplicationCustomizerProperties extends IGlobalChromeConfig, ISiteScopeProperties { }

const COMPONENT_ID: string = '7fd95978-df55-4c2f-897b-5530b9b4c99a';

/**
 * NSPA global chrome for modern pages on SharePoint 2019 / SE:
 * - Top placeholder: simulated hub navigation ("NSPA Network") + governance advisory, then the search
 *   box and the site menu (SharePoint global navigation) drawn over the site header (HeaderLayer)
 * - Bottom placeholder: institutional footer
 * Links come from the Global Navigation list (src/models/navigation).
 * Uses only the official placeholder API — no dependency on SharePoint's own DOM.
 */
export default class NspaGlobalChromeApplicationCustomizer
  extends BaseApplicationCustomizer<INspaGlobalChromeApplicationCustomizerProperties> {

  private _top: PlaceholderContent | undefined;
  private _bottom: PlaceholderContent | undefined;
  private _config: IGlobalChromeConfig;
  private _menu: IMenuNode[] = [];
  private _noticeService: NoticeService;
  private _allNotices: ISiteNotice[] = [];
  private _noticeTimer: number;

  @override
  public onInit(): Promise<void> {
    // From the root web, also run in every subsite (src/common/siteCustomizer.ts)
    syncSiteCustomizer(this.context, COMPONENT_ID, 'NSPA Global Chrome', this.properties);
    // Registered twice on this page (app feature + site collection copy): only the first instance renders
    if (!claimCustomizer(COMPONENT_ID, this)) { return Promise.resolve(); }
    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);
    this._config = mergeConfig(this.properties);

    const origin: string = this.context.pageContext.web.absoluteUrl.replace(/^(https?:\/\/[^\/]+).*$/, '$1');
    const siteUrl: string = this.context.pageContext.site.serverRelativeUrl;
    const navigations: NavigationService[] = navigationWebUrls(this._config.navigationWebUrl, siteUrl)
      .map((webUrl: string) => new NavigationService(this.context.spHttpClient, origin, webUrl, this._config.navigationListUrl));

    this._initNotices(origin, siteUrl);

    // Render at once (cache or configured links), then refresh from the list
    this._applyNavigation(this._cachedNavigation(navigations));
    this.context.placeholderProvider.changedEvent.add(this, this._renderPlaceholders);
    this._renderPlaceholders();
    this._loadNavigation(navigations, 0).then((items: INavigationItem[]) => {
      if (items) {
        this._applyNavigation(items);
        this._renderPlaceholders();
      } else {
        Log.warn(LOG_SOURCE, `Global Navigation list not found in ${navigations.map((n: NavigationService) => n.listUrl).join(', ')}: `
          + 'showing the configured links. Set navigationWebUrl in the customizer properties if the list is elsewhere.');
        console.warn(`[${LOG_SOURCE}] Global Navigation list not found in`, navigations.map((n: NavigationService) => n.listUrl));
      }
    });
    this._initMenu(origin, siteUrl);
    return Promise.resolve();
  }

  /** Site menu: SharePoint global navigation of the site collection root (cache first, then the server); the mock in the local workbench. */
  private _initMenu(origin: string, siteUrl: string): void {
    if (!this._config.menu.enabled) { return; }
    if (Environment.type === EnvironmentType.Local) {
      this._setMenu(topNavigationMock());
      return;
    }
    const webUrl: string = menuWebUrl(this._config.menu.webUrl, origin, siteUrl);
    const service: GlobalNavigationService = new GlobalNavigationService(this.context.spHttpClient, webUrl);
    const cached: IMenuNode[] = service.cached();
    if (cached) { this._setMenu(cached); }
    service.load().then((nodes: IMenuNode[]) => {
      if (nodes) {
        this._setMenu(nodes);
      } else {
        Log.warn(LOG_SOURCE, `Global navigation of ${webUrl} could not be read: no site menu.`);
      }
    });
  }

  /**
   * html.nspa-has-menu makes nspa-modern.css keep room for the menu under the header (and hide the
   * header's own navigation of communication sites), only while there is a menu to show.
   */
  private _setMenu(nodes: IMenuNode[]): void {
    this._menu = nodes || [];
    const root: HTMLElement = document.documentElement;
    const name: string = 'nspa-has-menu';
    const has: boolean = (' ' + root.className + ' ').indexOf(' ' + name + ' ') >= 0;
    if (this._menu.length && !has) {
      root.className = (root.className + ' ' + name).trim();
    } else if (!this._menu.length && has) {
      root.className = (' ' + root.className + ' ').replace(' ' + name + ' ', ' ').trim();
    }
    this._renderPlaceholders();
  }

  private _cachedNavigation(navigations: NavigationService[]): INavigationItem[] {
    for (let i: number = 0; i < navigations.length; i++) {
      const items: INavigationItem[] = navigations[i].cached();
      if (items) { return items; }
    }
    return undefined;
  }

  /** First location where the list can be read (undefined = none). */
  private _loadNavigation(navigations: NavigationService[], index: number): Promise<INavigationItem[]> {
    if (index >= navigations.length) { return Promise.resolve(undefined); }
    return navigations[index].load().then((items: INavigationItem[]) =>
      items ? items : this._loadNavigation(navigations, index + 1));
  }

  /**
   * Site notices: from the session cache at once, then from the list, and again every 5 minutes while the
   * page stays open (a maintenance notice also reaches users who keep the page open).
   */
  private _initNotices(origin: string, siteUrl: string): void {
    const n: INoticesConfig = this._config.notices;
    if (!n || !n.enabled) { return; }
    this._noticeService = new NoticeService(this.context.spHttpClient, origin,
      navigationWebUrls(this._config.navigationWebUrl, siteUrl), n.listUrl || 'Lists/NspaSiteNotices');
    this._allNotices = this._noticeService.cached() || [];
    const refresh: () => void = () => {
      this._noticeService.load().then((notices: ISiteNotice[]) => {
        this._allNotices = notices;
        this._renderPlaceholders();
      });
    };
    refresh();
    this._noticeTimer = window.setInterval(refresh, 5 * 60000);
  }

  private _visibleNotices(): ISiteNotice[] {
    if (!this._noticeService) { return []; }
    return visibleNotices(this._allNotices, new Date(), this._noticeService.dismissed(), this._config.notices.max || 3);
  }

  private _dismissNotice(notice: ISiteNotice): void {
    this._noticeService.dismiss(dismissKey(notice));
    this._renderPlaceholders();
  }

  @override
  public onDispose(): void {
    if (this._noticeTimer) { window.clearInterval(this._noticeTimer); }
    this._disposePlaceholder(this._top);
    this._disposePlaceholder(this._bottom);
    releaseCustomizer(COMPONENT_ID, this);
  }

  /** List items replace the configured links of each area that has items. */
  private _applyNavigation(items: INavigationItem[]): void {
    if (!items || !items.length) { return; }
    const global: INavLink[] = toNavLinks(items, 'Global navigation');
    const footer: INavLink[] = toNavLinks(items, 'Footer');
    if (global.length) { this._config.links = global; }
    if (footer.length) { this._config.footer = { ...this._config.footer, links: footer }; }
  }

  private _renderPlaceholders(): void {
    const config: IGlobalChromeConfig = this._config;

    if (!this._top) {
      this._top = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top, { onDispose: this._disposePlaceholder });
      if (!this._top) { Log.warn(LOG_SOURCE, 'Top placeholder is not available on this page.'); }
    }
    if (this._top) {
      ReactDom.render(
        React.createElement('div', { className: styles.chrome },
          React.createElement(SiteNotices, {
            notices: this._visibleNotices(),
            regionLabel: strings.NoticesRegionLabel,
            typeLabels: {
              Critical: strings.NoticeCritical,
              Warning: strings.NoticeWarning,
              Maintenance: strings.NoticeMaintenance,
              Information: strings.NoticeInformation
            },
            dismissLabel: strings.NoticeDismiss,
            moreLabel: strings.NoticeMore,
            onDismiss: (notice: ISiteNotice) => this._dismissNotice(notice)
          }),
          React.createElement(GlobalNav, {
            networkLabel: config.networkLabel,
            homeUrl: config.homeUrl,
            links: config.links,
            mobileMenuLabel: strings.MobileMenuLabel,
            navAriaLabel: strings.NavAriaLabel
          }),
          config.advisory && config.advisory.enabled
            ? React.createElement(GovernanceAdvisory, { advisory: config.advisory, regionLabel: strings.AdvisoryRegionLabel })
            : null,
          React.createElement(HeaderLayer, {
            search: config.search && config.search.enabled
              ? React.createElement(SearchBox, {
                placeholder: config.search.placeholder || strings.SearchPlaceholder,
                label: strings.SearchLabel,
                buttonLabel: strings.SearchButton,
                initialQuery: this._currentQuery(),
                onSearch: (query: string) => {
                  window.location.href = searchResultsUrl(query, config.search.resultsUrl, this.context.pageContext.site.serverRelativeUrl);
                }
              })
              : undefined,
            menu: this._menu.length
              ? React.createElement(SiteMenu, {
                nodes: this._menu,
                ariaLabel: strings.MenuAriaLabel,
                mobileLabel: strings.MenuMobileLabel
              })
              : undefined
          })
        ),
        this._top.domElement);
    }

    if (!this._bottom) {
      this._bottom = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Bottom, { onDispose: this._disposePlaceholder });
      if (!this._bottom) { Log.warn(LOG_SOURCE, 'Bottom placeholder is not available on this page.'); }
    }
    if (this._bottom) {
      ReactDom.render(
        React.createElement('div', { className: styles.chrome },
          React.createElement(Footer, { footer: config.footer, linksAriaLabel: strings.FooterLinksAriaLabel })),
        this._bottom.domElement);
    }
  }

  /** ?k= / ?q= of the current page (a results page), shown in the search box. */
  private _currentQuery(): string {
    const match: RegExpMatchArray = window.location.search.match(/[?&](?:k|q)=([^&#]*)/);
    if (!match) { return ''; }
    try { return decodeURIComponent(match[1].replace(/\+/g, ' ')); } catch (e) { return match[1]; }
  }

  private _disposePlaceholder(placeholder: PlaceholderContent): void {
    if (placeholder && placeholder.domElement) {
      ReactDom.unmountComponentAtNode(placeholder.domElement);
    }
  }
}
