import * as React from 'react';
import * as ReactDom from 'react-dom';
import { override } from '@microsoft/decorators';
import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';

import * as strings from 'NspaGlobalChromeApplicationCustomizerStrings';
import { IGlobalChromeConfig, mergeConfig } from './IGlobalChromeConfig';
import { NavigationService } from './NavigationService';
import { INavigationItem, INavLink, toNavLinks } from '../../models/navigation/NavigationLink';
import { GlobalNav } from './components/GlobalNav';
import { GovernanceAdvisory } from './components/GovernanceAdvisory';
import { Footer } from './components/Footer';
import styles from './components/GlobalChrome.module.scss';

const LOG_SOURCE: string = 'NspaGlobalChromeApplicationCustomizer';

/**
 * ClientSideComponentProperties. See IGlobalChromeConfig for the shape and
 * sharepoint/assets/elements.xml for the deployed defaults.
 */
export interface INspaGlobalChromeApplicationCustomizerProperties extends IGlobalChromeConfig { }

/**
 * NSPA global chrome for modern pages on SharePoint 2019 / SE:
 * - Top placeholder: simulated hub navigation ("NSPA Network") + governance advisory
 * - Bottom placeholder: institutional footer
 * Links come from the Global Navigation list (src/models/navigation); classic pages read
 * the same list through nspa-navigation.js in the master page.
 * Uses only the official placeholder API — no dependency on SharePoint's own DOM.
 */
export default class NspaGlobalChromeApplicationCustomizer
  extends BaseApplicationCustomizer<INspaGlobalChromeApplicationCustomizerProperties> {

  private _top: PlaceholderContent | undefined;
  private _bottom: PlaceholderContent | undefined;
  private _config: IGlobalChromeConfig;

  @override
  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);
    this._config = mergeConfig(this.properties);

    const origin: string = this.context.pageContext.web.absoluteUrl.replace(/^(https?:\/\/[^\/]+).*$/, '$1');
    const navigation: NavigationService = new NavigationService(
      this.context.spHttpClient, origin, this._config.navigationWebUrl, this._config.navigationListUrl);

    // Render at once (cache or configured links), then refresh from the list
    this._applyNavigation(navigation.cached());
    this.context.placeholderProvider.changedEvent.add(this, this._renderPlaceholders);
    this._renderPlaceholders();
    navigation.load().then((items: INavigationItem[]) => {
      if (items) {
        this._applyNavigation(items);
        this._renderPlaceholders();
      }
    });
    return Promise.resolve();
  }

  @override
  public onDispose(): void {
    this._disposePlaceholder(this._top);
    this._disposePlaceholder(this._bottom);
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
          React.createElement(GlobalNav, {
            networkLabel: config.networkLabel,
            homeUrl: config.homeUrl,
            links: config.links,
            mobileMenuLabel: strings.MobileMenuLabel,
            navAriaLabel: strings.NavAriaLabel
          }),
          config.advisory && config.advisory.enabled
            ? React.createElement(GovernanceAdvisory, { advisory: config.advisory, regionLabel: strings.AdvisoryRegionLabel })
            : null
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

  private _disposePlaceholder(placeholder: PlaceholderContent): void {
    if (placeholder && placeholder.domElement) {
      ReactDom.unmountComponentAtNode(placeholder.domElement);
    }
  }
}
