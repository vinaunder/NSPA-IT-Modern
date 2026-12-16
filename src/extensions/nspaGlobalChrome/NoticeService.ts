import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { createMapContext } from '../../common/ListRepository';
import { ISiteNotice, SITE_NOTICES_LIST } from '../../models/notices/SiteNotice';
import { pruneDismissed } from '../../models/notices/noticeRules';

/** Notices are read at most every 2 minutes per browser tab (session cache), so a new notice shows quickly. */
const CACHE_MINUTES: number = 2;
const DISMISSED_KEY: string = 'nspa-notices-dismissed';

/**
 * Reads the NSPA Site Notices list (src/models/notices) from the first site that has it (same sites as the
 * Global Navigation list). Resolves [] when there is no list or it cannot be read: no notice, no error.
 */
export class NoticeService {
  constructor(private _client: SPHttpClient, private _origin: string, private _webUrls: string[], private _listUrl: string) { }

  public cached(): ISiteNotice[] {
    try {
      const entry: { time: number; items: ISiteNotice[] } = JSON.parse(window.sessionStorage.getItem(this._cacheKey) || 'null');
      return entry && Date.now() - entry.time < CACHE_MINUTES * 60000 ? entry.items : undefined;
    } catch (e) {
      return undefined;
    }
  }

  public load(): Promise<ISiteNotice[]> {
    return this._loadFrom(0).then((items: ISiteNotice[]) => {
      const notices: ISiteNotice[] = items || [];
      try {
        window.sessionStorage.setItem(this._cacheKey, JSON.stringify({ time: Date.now(), items: notices }));
      } catch (e) { /* storage full or disabled */ }
      this._saveDismissed(pruneDismissed(this.dismissed(), notices));
      return notices;
    });
  }

  /** Keys of the notices this user closed in this browser (noticeRules.dismissKey). */
  public dismissed(): string[] {
    try {
      const value: any = JSON.parse(window.localStorage.getItem(DISMISSED_KEY) || '[]');
      return value instanceof Array ? value : [];
    } catch (e) {
      return [];
    }
  }

  public dismiss(key: string): void {
    const keys: string[] = this.dismissed();
    if (keys.indexOf(key) < 0) { keys.push(key); }
    this._saveDismissed(keys);
  }

  private _loadFrom(index: number): Promise<ISiteNotice[]> {
    if (index >= this._webUrls.length) { return Promise.resolve(undefined); }
    const web: string = this._webUrls[index].replace(/\/$/, '');
    const webUrl: string = `${this._origin}${web}`;
    const listUrl: string = `${web}/${this._listUrl}`;
    const url: string = `${webUrl}/_api/web/GetList(@u)/items?$select=${SITE_NOTICES_LIST.select.join(',')}`
      + `&$orderby=${SITE_NOTICES_LIST.orderBy}&$top=50&@u='${encodeURIComponent(listUrl)}'`;
    return this._client.get(url, SPHttpClient.configurations.v1, { headers: { 'Accept': 'application/json;odata=nometadata', 'odata-version': '3.0' } })
      .then((response: SPHttpClientResponse) => response.ok ? response.json() : undefined)
      .catch(() => undefined)
      .then((json: any) => json
        ? (json.value as any[]).map((row: any) => SITE_NOTICES_LIST.fromItem(row, createMapContext(webUrl)))
        : this._loadFrom(index + 1));
  }

  private _saveDismissed(keys: string[]): void {
    try {
      window.localStorage.setItem(DISMISSED_KEY, JSON.stringify(keys));
    } catch (e) { /* storage disabled: the notice shows again on the next page */ }
  }

  private get _cacheKey(): string { return `nspa-notices:${this._webUrls.join('|')}/${this._listUrl}`; }
}
