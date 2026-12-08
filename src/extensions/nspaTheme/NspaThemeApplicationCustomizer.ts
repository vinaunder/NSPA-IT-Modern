import { override } from '@microsoft/decorators';
import { Log } from '@microsoft/sp-core-library';
import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import { SPPermission } from '@microsoft/sp-page-context';

import { ThemeProvisioner, IThemeResult } from './ThemeProvisioner';

const LOG_SOURCE: string = 'NspaThemeApplicationCustomizer';

/** Solution version from config/package-solution.json, injected at build time (gulpfile.js). */
declare const __NSPA_SOLUTION_VERSION__: string;

/** ClientSideComponentProperties (sharepoint/assets/elements.xml). Every property is optional. */
export interface INspaThemeApplicationCustomizerProperties {
  /** Body font of the font scheme. Default "Segoe UI". */
  bodyFont?: string;
  /** Title/heading font. Default "Segoe UI Semibold". */
  headingFont?: string;
  /** WOFF served by the farm for the fonts above (e.g. Inter), so clients without it installed can use it. */
  fontWoffUrl?: string;
  /** On the root web, also brand every subsite. Default true. */
  cascadeToSubsites?: boolean;
  /** Upload NspaMinimal.master and make it the master page (classic pages). Default true. */
  applyMasterPage?: boolean;
  /** Upload the NSPA logo and set it as the site logo. Default true. */
  applyLogo?: boolean;
  /** Overrides the solution version as the "apply once" key (e.g. "theme-2"), to re-apply without a new package. */
  themeVersion?: string;
}

/**
 * Applies the NSPA branding once per web and per version: theme (composed look: colour palette + font
 * scheme from the design tokens), classic master page (NspaMinimal.master) and site logo. The version applied is kept in the web's property bag (NspaThemeVersion) and
 * compared on load, so after the first successful run each page costs at most one cached check.
 * Renders nothing; only users allowed to change the look (Apply Theme and Border) trigger the update.
 */
export default class NspaThemeApplicationCustomizer extends BaseApplicationCustomizer<INspaThemeApplicationCustomizerProperties> {
  @override
  public onInit(): Promise<void> {
    // Never block the page: the check runs after init
    window.setTimeout(() => this._ensureTheme(), 0);
    return Promise.resolve();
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
      masterPage: p.applyMasterPage !== false,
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
