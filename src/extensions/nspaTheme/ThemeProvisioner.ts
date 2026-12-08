import { SPHttpClient } from '@microsoft/sp-http';
import { Log } from '@microsoft/sp-core-library';

import { SpRestService } from '../../common/SpRestService';
import { buildColorPalette, buildFontScheme, IFontOptions } from './NspaThemeDefinition';
import { brandingFiles, IBrandingFile, MASTER_PAGE_FILE, LOGO_FILE } from './BrandingAssets';

const LOG_SOURCE: string = 'NspaThemeProvisioner';

/** Property bag key holding the solution version whose branding was applied to the web. */
export const THEME_VERSION_KEY: string = 'NspaThemeVersion';
const PALETTE_FILE: string = 'nspa.spcolor';
const FONT_FILE: string = 'nspa.spfont';
const COMMENT: string = 'NSPA branding';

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
  /** Upload NspaMinimal.master (+ CSS / navigation script) and make it the master page of each web (classic pages). */
  masterPage: boolean;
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
  masterPage?: string;
  logo?: string;
}

/**
 * Applies the NSPA branding once per web and per solution version:
 *  1. reads NspaThemeVersion from the web's property bag — equal to the version → nothing to do;
 *  2. writes the files to the site collection galleries: nspa.spcolor / nspa.spfont (_catalogs/theme/15) and,
 *     when enabled, the master page, its CSS / navigation script and the logo (_catalogs/masterpage/nspa),
 *     checked in and approved so every reader gets them;
 *  3. per web: applies the composed look (SP.Web.ApplyTheme), sets MasterUrl / CustomMasterUrl and SiteLogoUrl,
 *     then stores the version in the property bag;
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
    const site: string = this._target.siteServerRelativeUrl.replace(/\/$/, '');
    const themeGallery: string = `${site}/_catalogs/theme/15`;
    const brandFolder: string = `${site}/_catalogs/masterpage/nspa`;
    const urls: IBrandingUrls = {
      palette: `${themeGallery}/${PALETTE_FILE}`,
      font: `${themeGallery}/${FONT_FILE}`,
      masterPage: this._options.masterPage ? `${brandFolder}/${MASTER_PAGE_FILE}` : undefined,
      logo: this._options.logo ? `${brandFolder}/${LOGO_FILE}` : undefined
    };
    return this._ensureFiles(themeGallery, brandFolder, urls, version)
      .then(() => this._keepPublished(urls))
      .then(() => this._applyToWeb(this._target.webUrl, urls, version, true, result))
      .then(() => cascade && this._target.isRootWeb ? this._applyToSubwebs(this._target.webUrl, urls, version, result) : undefined)
      .then(() => result);
  }

  /**
   * Writes the files when the root web has an older version stamp or a file is missing. Someone who can
   * brand a subsite but cannot write to the root galleries still succeeds when the files are already there.
   */
  private _ensureFiles(themeGallery: string, brandFolder: string, urls: IBrandingUrls, version: string): Promise<void> {
    const root: SpRestService = this._rest(this._target.siteUrl);
    const required: string[] = [urls.palette, urls.font, urls.masterPage, urls.logo].filter((u: string) => !!u);
    const allExist: () => Promise<boolean> = () =>
      Promise.all(required.map((u: string) => root.fileExists(u))).then((exists: boolean[]) => exists.every((e: boolean) => e));
    const upload: () => Promise<void> = () => {
      const xml: (text: string) => Blob = (text: string) => new Blob([text], { type: 'text/xml' });
      let chain: Promise<void> = root.uploadFile(themeGallery, PALETTE_FILE, xml(buildColorPalette()), true)
        .then(() => root.uploadFile(themeGallery, FONT_FILE, xml(buildFontScheme(this._options.fonts)), true));
      if (urls.masterPage || urls.logo) {
        const files: IBrandingFile[] = brandingFiles(this._target.siteServerRelativeUrl)
          .filter((f: IBrandingFile) => f.name === LOGO_FILE ? !!urls.logo : !!urls.masterPage);
        chain = chain
          .then(() => root.ensureFolder(brandFolder))
          .then(() => files.reduce(
            (c: Promise<void>, f: IBrandingFile) => c
              .then(() => root.uploadFile(brandFolder, f.name, f.content, true))
              .then(() => root.publishFile(`${brandFolder}/${f.name}`, COMMENT)),
            Promise.resolve()));
      }
      return chain;
    };
    return root.getWebProperty(THEME_VERSION_KEY).catch(() => '')
      .then((rootVersion: string) => rootVersion === version
        ? allExist().then((ok: boolean) => ok ? undefined : upload())
        : upload())
      .catch((e: Error) => allExist().then((ok: boolean) => {
        if (!ok) { throw e; }
        Log.warn(LOG_SOURCE, `Branding files not updated (${e.message}); using the ones already in the galleries.`);
      }));
  }

  /**
   * A master page or logo still pending (checked out, draft, awaiting approval) would break classic pages
   * or show a broken image for readers: such files are not applied this time (the theme still is).
   */
  private _keepPublished(urls: IBrandingUrls): Promise<void> {
    const root: SpRestService = this._rest(this._target.siteUrl);
    const check: (key: 'masterPage' | 'logo') => Promise<void> = (key: 'masterPage' | 'logo') => !urls[key]
      ? Promise.resolve()
      : root.isFilePublished(urls[key]).then((published: boolean) => {
          if (published) { return; }
          Log.warn(LOG_SOURCE, `${urls[key]} is not published/approved yet: not applied. Approve it in the master page gallery.`);
          urls[key] = undefined;
        });
    return check('masterPage').then(() => check('logo'));
  }

  private _applyToWeb(webUrl: string, urls: IBrandingUrls, version: string, force: boolean, result: IThemeResult): Promise<void> {
    const rest: SpRestService = this._rest(webUrl);
    return (force ? Promise.resolve('') : rest.getWebProperty(THEME_VERSION_KEY))
      .then((current: string) => {
        if (current === version) { return undefined; }
        const web: { [name: string]: string } = {};
        if (urls.masterPage) { web.MasterUrl = urls.masterPage; web.CustomMasterUrl = urls.masterPage; }
        if (urls.logo) { web.SiteLogoUrl = urls.logo; }
        return rest.applyTheme(urls.palette, urls.font, true)
          .then(() => Object.keys(web).length ? rest.updateWeb(web) : undefined)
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
