import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { INavigationItem, NAVIGATION_LIST } from '../../models/navigation/NavigationLink';
import { createMapContext } from '../../common/ListRepository';
import { IMenuNode, toMenuNodes } from '../../models/navigation/MenuNode';

/** Session cache key and lifetime of the navigation links. */
const CACHE_MINUTES: number = 10;

interface ICacheEntry {
  time: number;
  items: INavigationItem[];
}

/**
 * Reads the Global Navigation list (model: src/models/navigation) from the site that
 * holds it. Resolves undefined when the list does not exist or cannot be read, so the
 * chrome keeps its configured / mock links.
 */
export class NavigationService {
  private _webUrl: string;
  private _listUrl: string;

  /**
   * @param origin  scheme + host of the current page, e.g. https://intranet
   * @param navigationWebUrl  server-relative URL of the site with the list, e.g. "/sites/NSPAModern"
   * @param navigationListUrl  web-relative list URL, e.g. "Lists/GlobalNavigation"
   */
  constructor(private _client: SPHttpClient, origin: string, navigationWebUrl: string, navigationListUrl: string) {
    const web: string = (navigationWebUrl || '/').replace(/\/$/, '');
    this._webUrl = `${origin}${web}`;
    this._listUrl = `${web}/${navigationListUrl || NAVIGATION_LIST.url}`;
  }

  /** Server-relative URL of the list read by this service (for logs). */
  public get listUrl(): string { return this._listUrl; }

  /** Cached items (if still fresh), so the chrome renders without waiting. */
  public cached(): INavigationItem[] {
    try {
      const entry: ICacheEntry = JSON.parse(window.sessionStorage.getItem(this._cacheKey) || 'null');
      return entry && Date.now() - entry.time < CACHE_MINUTES * 60000 ? entry.items : undefined;
    } catch (e) {
      return undefined;
    }
  }

  public load(): Promise<INavigationItem[]> {
    const url: string = `${this._webUrl}/_api/web/GetList(@u)/items?$select=${NAVIGATION_LIST.select.join(',')}`
      + `&$orderby=${NAVIGATION_LIST.orderBy}&$top=500&@u='${encodeURIComponent(this._listUrl)}'`;
    return this._client.get(url, SPHttpClient.configurations.v1, { headers: { 'Accept': 'application/json;odata=nometadata', 'odata-version': '3.0' } })
      .then((response: SPHttpClientResponse) => response.ok ? response.json() : undefined)
      .then((json: any) => {
        if (!json) { return undefined; }
        const items: INavigationItem[] = (json.value as any[]).map((row: any) => NAVIGATION_LIST.fromItem(row, createMapContext(this._webUrl)));
        try {
          window.sessionStorage.setItem(this._cacheKey, JSON.stringify({ time: Date.now(), items }));
        } catch (e) { /* storage full or disabled */ }
        return items;
      })
      .catch(() => undefined);
  }

  private get _cacheKey(): string { return `nspa-nav:${this._listUrl}`; }
}

/**
 * Reads the SharePoint global navigation of a site for the site menu of the header (categories and their
 * links): /_api/navigation/MenuState with GlobalNavigationSwitchableProvider, which gives what SharePoint
 * shows, structural or managed (term store) navigation, subsites and pages included. When that cannot be
 * read, the top link bar (/_api/web/Navigation/TopNavigationBar). Resolves undefined when neither can.
 */
export class GlobalNavigationService {
  private _webUrl: string;

  /** @param webUrl  absolute URL of the site whose global navigation is shown */
  constructor(private _client: SPHttpClient, webUrl: string) {
    this._webUrl = (webUrl || '').replace(/\/+$/, '');
  }

  /** Cached nodes (if still fresh), so the menu renders without waiting. */
  public cached(): IMenuNode[] {
    try {
      const entry: { time: number; nodes: IMenuNode[] } = JSON.parse(window.sessionStorage.getItem(this._cacheKey) || 'null');
      return entry && Date.now() - entry.time < CACHE_MINUTES * 60000 ? entry.nodes : undefined;
    } catch (e) {
      return undefined;
    }
  }

  public load(): Promise<IMenuNode[]> {
    const menuState: string = `${this._webUrl}/_api/navigation/MenuState?mapprovidername='GlobalNavigationSwitchableProvider'`;
    const topBar: string = `${this._webUrl}/_api/web/Navigation/TopNavigationBar?$expand=Children`;
    return this._get(menuState)
      .then((json: any) => json ? toMenuNodes(json.Nodes) // tslint:disable-line:no-any
        : this._get(topBar).then((top: any) => top ? toMenuNodes(top.value) : undefined)) // tslint:disable-line:no-any
      .then((nodes: IMenuNode[]) => {
        if (nodes) {
          try {
            window.sessionStorage.setItem(this._cacheKey, JSON.stringify({ time: Date.now(), nodes }));
          } catch (e) { /* storage full or disabled */ }
        }
        return nodes;
      });
  }

  private _get(url: string): Promise<any> { // tslint:disable-line:no-any
    const options: any = { headers: { 'Accept': 'application/json;odata=nometadata', 'odata-version': '3.0' } }; // tslint:disable-line:no-any
    return this._client.get(url, SPHttpClient.configurations.v1, options)
      .then((response: SPHttpClientResponse) => response.ok ? response.json() : undefined)
      .catch(() => undefined);
  }

  private get _cacheKey(): string { return `nspa-globalnav:${this._webUrl}`; }
}
