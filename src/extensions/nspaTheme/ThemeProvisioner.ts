import { SPHttpClient } from '@microsoft/sp-http';
import { Log } from '@microsoft/sp-core-library';

import { SpRestService } from '../../common/SpRestService';
import { buildColorPalette, buildFontScheme, IFontOptions } from './NspaThemeDefinition';
import { LOGO_FILE, logoBlob } from './BrandingAssets';

const LOG_SOURCE: string = 'NspaThemeProvisioner';

/** Property bag key holding the solution version whose branding was applied to the web. */
export const THEME_VERSION_KEY: string = 'NspaThemeVersion';
const PALETTE_FILE: string = 'nspa.spcolor';
const FONT_FILE: string = 'nspa.spfont';

export interface IThemeTarget {
  /** Absolute URL of the current web. */
  webUrl: string;
  /** Absolute URL of the site collection root web (galleries). */
  siteUrl: string;
  /** Server-relative URL of the site collection. */
  siteServerRelativeUrl: string;
  /** Whether the current web is the site collection root. */
  isRootWeb: boolean;
}

export interface IBrandingOptions {
  fonts: IFontOptions;
  /** Upload the NSPA logo and set it as the site logo of each web. */
  logo: boolean;
}

export interface IThemeResult {
  /** Webs branded in this run (absolute URLs). */
  applied: string[];
  /** Webs that failed, with the error. */
  failed: Array<{ web: string; error: string }>;
}

/** Server-relative URLs of the uploaded files, used by every web of the site collection. */
interface IBrandingUrls {
  palette: string;
  font: string;
  logo?: string;
}

/**
 * Applies the NSPA branding once per web and per solution version:
 *  1. reads NspaThemeVersion from the web's property bag — equal to the version → nothing to do;
 *  2. writes nspa.spcolor, nspa.spfont and (when enabled) nspa-logo.png to the site collection theme
 *     gallery (_catalogs/theme/15: no check-out or approval);
 *  3. per web: applies the composed look (SP.Web.ApplyTheme), sets SiteLogoUrl, then stores the version;
 *  4. on the root web, does step 3 for every subsite (recursively): one visit brands the whole site collection.
 * Subsites created later are branded on their first visit by someone allowed to change the look.
 */
export class ThemeProvisioner {
  constructor(private _client: SPHttpClient, private _target: IThemeTarget, private _options: IBrandingOptions) { }

  /** Version stored in the current web ('' when the branding was never applied). */
  public appliedVersion(): Promise<string> {
    return this._rest(this._target.webUrl).getWebProperty(THEME_VERSION_KEY).then((v: string) => v || '');
  }

  public apply(version: string, cascade: boolean): Promise<IThemeResult> {
    const result: IThemeResult = { applied: [], failed: [] };
    const gallery: string = `${this._target.siteServerRelativeUrl.replace(/\/$/, '')}/_catalogs/theme/15`;
    const urls: IBrandingUrls = {
      palette: `${gallery}/${PALETTE_FILE}`,
      font: `${gallery}/${FONT_FILE}`,
      logo: this._options.logo ? `${gallery}/${LOGO_FILE}` : undefined
    };
    return this._ensureFiles(gallery, urls, version)
      .then(() => this._applyToWeb(this._target.webUrl, urls, version, true, result))
      .then(() => cascade && this._target.isRootWeb ? this._applyToSubwebs(this._target.webUrl, urls, version, result) : undefined)
      .then(() => result);
  }

  /**
   * Writes the files when the root web has an older version stamp or a file is missing. Someone who can
   * brand a subsite but cannot write to the root gallery still succeeds when the files are already there.
   */
  private _ensureFiles(gallery: string, urls: IBrandingUrls, version: string): Promise<void> {
    const root: SpRestService = this._rest(this._target.siteUrl);
    const required: string[] = [urls.palette, urls.font, urls.logo].filter((u: string) => !!u);
    const allExist: () => Promise<boolean> = () =>
      Promise.all(required.map((u: string) => root.fileExists(u))).then((exists: boolean[]) => exists.every((e: boolean) => e));
    const upload: () => Promise<void> = () => {
      const xml: (text: string) => Blob = (text: string) => new Blob([text], { type: 'text/xml' });
      return root.uploadFile(gallery, PALETTE_FILE, xml(buildColorPalette()), true)
        .then(() => root.uploadFile(gallery, FONT_FILE, xml(buildFontScheme(this._options.fonts)), true))
        .then(() => urls.logo ? root.uploadFile(gallery, LOGO_FILE, logoBlob(), true) : undefined);
    };
    return root.getWebProperty(THEME_VERSION_KEY).catch(() => '')
      .then((rootVersion: string) => rootVersion === version
        ? allExist().then((ok: boolean) => ok ? undefined : upload())
        : upload())
      .catch((e: Error) => allExist().then((ok: boolean) => {
        if (!ok) { throw e; }
        Log.warn(LOG_SOURCE, `Branding files not updated (${e.message}); using the ones already in the gallery.`);
      }));
  }

  private _applyToWeb(webUrl: string, urls: IBrandingUrls, version: string, force: boolean, result: IThemeResult): Promise<void> {
    const rest: SpRestService = this._rest(webUrl);
    return (force ? Promise.resolve('') : rest.getWebProperty(THEME_VERSION_KEY))
      .then((current: string) => {
        if (current === version) { return undefined; }
        return rest.applyTheme(urls.palette, urls.font, true)
          .then(() => urls.logo ? rest.updateWeb({ SiteLogoUrl: urls.logo }) : undefined)
          .then(() => rest.setWebProperty(THEME_VERSION_KEY, version))
          .then(() => { result.applied.push(webUrl); });
      })
      .catch((e: Error) => {
        result.failed.push({ web: webUrl, error: e.message });
        if (force) { throw e; } // the current web must succeed; subsites are best effort
      });
  }

  /** Every subsite below the web, one after another (keeps the load on the farm low). */
  private _applyToSubwebs(webUrl: string, urls: IBrandingUrls, version: string, result: IThemeResult): Promise<void> {
    return this._rest(webUrl).getSubwebs()
      .then((webs: Array<{ Url: string }>) => webs.reduce(
        (chain: Promise<void>, web: { Url: string }) => chain
          .then(() => this._applyToWeb(web.Url, urls, version, false, result))
          .then(() => this._applyToSubwebs(web.Url, urls, version, result)),
        Promise.resolve()))
      .catch((e: Error) => { result.failed.push({ web: webUrl, error: `subsites: ${e.message}` }); });
  }

  private _rest(webUrl: string): SpRestService {
    return new SpRestService(this._client, webUrl);
  }
}
