import { override } from '@microsoft/decorators';
import { Log } from '@microsoft/sp-core-library';
import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import { SPPermission } from '@microsoft/sp-page-context';

import { ThemeProvisioner, IThemeResult } from './ThemeProvisioner';
import { SITE_SUBTITLE_VARIABLE, cssString, siteSubtitleText } from './siteSubtitle';
import { ISiteScopeProperties, claimCustomizer, releaseCustomizer, syncSiteCustomizer } from '../../common/siteCustomizer';

/* tslint:disable:no-require-imports */
const MODERN_CSS: string = require('!!../../../tools/webpack/text-loader!../../../src/extensions/nspaTheme/nspa-modern.css');
/* tslint:enable:no-require-imports */
const MODERN_CSS_ID: string = 'nspa-modern-css';

const LOG_SOURCE: string = 'NspaThemeApplicationCustomizer';
const COMPONENT_ID: string = 'deed1f40-481c-4014-ac65-108325bac323';

/** Solution version from config/package-solution.json, injected at build time (gulpfile.js). */
declare const __NSPA_SOLUTION_VERSION__: string;

/** ClientSideComponentProperties (sharepoint/assets/elements.xml). Every property is optional. */
export interface INspaThemeApplicationCustomizerProperties extends ISiteScopeProperties {
  /** Body font of the font scheme. Default "Segoe UI". */
  bodyFont?: string;
  /** Title/heading font. Default "Segoe UI Semibold". */
  headingFont?: string;
  /** WOFF served by the farm for the fonts above (e.g. Inter), so clients without it installed can use it. */
  fontWoffUrl?: string;
  /** On the root web, also brand every subsite. Default true. */
  cascadeToSubsites?: boolean;
  /** Upload the NSPA logo and set it as the site logo. Default true. */
  applyLogo?: boolean;
  /** Inject nspa-modern.css (Figma page layout on modern pages: 1280 column, background, header). Default true. */
  modernCss?: boolean;
  /** With modernCss: hide the site navigation sidebar (pages and list views). Default true. */
  hideSiteNav?: boolean;
  /**
   * With modernCss: line under the site title when the site has no description.
   * Default "NATO Support and Procurement Agency"; "" shows no line on those sites.
   */
  siteSubtitle?: string;
  /** Overrides the solution version as the "apply once" key (e.g. "theme-2"), to re-apply without a new package. */
  themeVersion?: string;
}

/**
 * Applies the NSPA branding once per web and per version: theme (composed look: colour palette + font
 * scheme from the design tokens) and site logo. The version applied is kept in the web's property bag (NspaThemeVersion) and
 * compared on load, so after the first successful run each page costs at most one cached check.
 * On every modern page it also injects nspa-modern.css (unless modernCss is false).
 * Renders nothing; only users allowed to change the look (Apply Theme and Border) trigger the update.
 */
export default class NspaThemeApplicationCustomizer extends BaseApplicationCustomizer<INspaThemeApplicationCustomizerProperties> {
  @override
  public onInit(): Promise<void> {
    // From the root web, also run in every subsite (src/common/siteCustomizer.ts)
    syncSiteCustomizer(this.context, COMPONENT_ID, 'NSPA Theme', this.properties);
    // Registered twice on this page (app feature + site collection copy): only the first instance works
    if (!claimCustomizer(COMPONENT_ID, this)) { return Promise.resolve(); }
    this._applyModernCss();
    this._applySiteSubtitle();
    // Never block the page: the check runs after init
    window.setTimeout(() => this._ensureTheme(), 0);
    return Promise.resolve();
  }

  @override
  public onDispose(): void {
    releaseCustomizer(COMPONENT_ID, this);
  }

  /**
   * Adds nspa-modern.css once per page load (the customizer survives partial page navigation, and so do the
   * <style> element and the html classes). Every rule is scoped to html.nspa-modern.
   */
  private _applyModernCss(): void {
    const p: INspaThemeApplicationCustomizerProperties = this.properties || {};
    if (p.modernCss === false || document.getElementById(MODERN_CSS_ID)) { return; }
    const style: HTMLStyleElement = document.createElement('style');
    style.id = MODERN_CSS_ID;
    style.type = 'text/css';
    style.appendChild(document.createTextNode(MODERN_CSS));
    document.head.appendChild(style);
    const root: HTMLElement = document.documentElement;
    root.className += p.hideSiteNav === false ? ' nspa-modern' : ' nspa-modern nspa-hide-sitenav';
  }

  /**
   * Line under the site title = description of the site (Site information), else siteSubtitle.
   * Set as a CSS variable on <html> that nspa-modern.css uses; no SharePoint element is touched.
   */
  private _applySiteSubtitle(): void {
    const p: INspaThemeApplicationCustomizerProperties = this.properties || {};
    if (p.modernCss === false) { return; }
    const web: any = this.context.pageContext.web;
    const text: string = siteSubtitleText(web && web.description, p.siteSubtitle);
    const style: any = document.documentElement.style;
    if (style && style.setProperty) { style.setProperty(SITE_SUBTITLE_VARIABLE, cssString(text)); }
  }

  private _ensureTheme(): void {
    const p: INspaThemeApplicationCustomizerProperties = this.properties || {};
    const version: string = p.themeVersion || __NSPA_SOLUTION_VERSION__;
    const web: any = this.context.pageContext.web;
    const site: any = this.context.pageContext.site;
    const cacheKey: string = `nspa-theme:${web.id}`;

    // Already applied for this version (seen in this browser): no request at all
    if (this._storage(localStorage, cacheKey) === version) { return; }
    // Not allowed to theme this web: check the stamp once per session only
    if (!this._canApplyTheme() && this._storage(sessionStorage, cacheKey) === 'checked') { return; }

    const provisioner: ThemeProvisioner = new ThemeProvisioner(this.context.spHttpClient, {
      webUrl: web.absoluteUrl,
      siteUrl: site.absoluteUrl,
      siteServerRelativeUrl: site.serverRelativeUrl,
      isRootWeb: web.serverRelativeUrl.replace(/\/$/, '') === site.serverRelativeUrl.replace(/\/$/, '')
    }, {
      fonts: {
        bodyFont: p.bodyFont || 'Segoe UI',
        headingFont: p.headingFont || 'Segoe UI Semibold',
        woffUrl: p.fontWoffUrl || undefined
      },
      logo: p.applyLogo !== false
    });

    provisioner.appliedVersion()
      .then((applied: string) => {
        if (applied === version) {
          this._storage(localStorage, cacheKey, version);
          return undefined;
        }
        if (!this._canApplyTheme()) {
          this._storage(sessionStorage, cacheKey, 'checked');
          Log.info(LOG_SOURCE, `NSPA theme ${version} pending: waiting for a user allowed to change the look.`);
          return undefined;
        }
        return provisioner.apply(version, p.cascadeToSubsites !== false).then((result: IThemeResult) => {
          this._storage(localStorage, cacheKey, version);
          Log.info(LOG_SOURCE, `NSPA theme ${version} applied to ${result.applied.length} web(s).`);
          result.failed.forEach((f: { web: string; error: string }) => {
            Log.warn(LOG_SOURCE, `Theme not applied to ${f.web}: ${f.error}`);
            console.warn(`[NspaTheme] Not applied to ${f.web}: ${f.error}`); // tslint:disable-line:no-console
          });
          // The composed look takes effect on the next page load; reload once so the editor sees it
          if (result.applied.indexOf(web.absoluteUrl) >= 0) { window.location.reload(); }
        });
      })
      .catch((e: Error) => {
        Log.error(LOG_SOURCE, e);
        console.error(`[NspaTheme] Branding not applied: ${e.message}`); // tslint:disable-line:no-console
      });
  }

  private _canApplyTheme(): boolean {
    try {
      return this.context.pageContext.web.permissions.hasPermission(SPPermission.applyThemeAndBorder);
    } catch (e) {
      return false;
    }
  }

  /** Reads (value undefined) or writes a storage key; storage may be unavailable (private mode). */
  private _storage(storage: Storage, key: string, value?: string): string {
    try {
      if (value === undefined) { return storage.getItem(key); }
      storage.setItem(key, value);
    } catch (e) { /* storage unavailable */ }
    return undefined;
  }
}
