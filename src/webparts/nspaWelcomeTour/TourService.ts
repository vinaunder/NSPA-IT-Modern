import { SpRestService, IListInfo, IPagedItems } from '../../common/SpRestService';
import { ListProvisioner, expectedListUrl } from '../../common/ListProvisioner';
import { TOUR_COMPLETIONS_LIST } from '../../models/tour/TourStep';
import { completionFilter, seenStorageKey, tourKey } from '../../models/tour/tourState';

/**
 * "Has this user seen this tour version?" — NSPA Tour Completions list (one item per user and version),
 * with a browser cache so the list is read only until the tour was seen once in this browser.
 * Without the list (or when it cannot be read / written) the browser cache alone keeps the tour from
 * opening again in this browser.
 */
export class TourService {
  private _list: Promise<IListInfo>;

  constructor(
    private _rest: SpRestService,
    private _webServerRelativeUrl: string,
    private _webId: string,
    private _loginName: string,
    private _version: string) { }

  public get key(): string { return tourKey(this._version); }

  public get listUrl(): string { return expectedListUrl(this._webServerRelativeUrl, TOUR_COMPLETIONS_LIST); }

  /** The completions list, or undefined when it does not exist (read once). */
  public findList(): Promise<IListInfo> {
    if (!this._list) {
      this._list = this._rest.getListByUrl(this.listUrl).catch(() => undefined);
    }
    return this._list;
  }

  public seenInBrowser(): boolean {
    try {
      return window.localStorage.getItem(this._storageKey()) === '1';
    } catch (e) {
      return false; // storage blocked
    }
  }

  /**
   * true / false from the list; undefined when the list is missing or cannot be read
   * (the tour then does not open by itself, rather than opening on every visit).
   */
  public seenOnServer(): Promise<boolean> {
    return this.findList().then((list: IListInfo) => {
      if (!list) { return undefined; }
      return this._rest.getCurrentUserId()
        .then((userId: number) => this._rest.getItems<any>(list.Id, ['Id'], { filter: completionFilter(this.key, userId), top: 1 }))
        .then((page: IPagedItems<any>) => {
          const seen: boolean = page.items.length > 0;
          if (seen) { this._rememberInBrowser(); }
          return seen;
        });
    }).catch(() => undefined);
  }

  /** Finished or skipped: remembered in the browser at once, then in the list (errors ignored). */
  public markSeen(): Promise<void> {
    this._rememberInBrowser();
    return this.findList()
      .then((list: IListInfo) => list ? this._rest.addItem(list.Id, { Title: this.key }) : undefined)
      .then(() => undefined)
      .catch(() => undefined);
  }

  /** Editors: creates the completions list with item-level permissions and Contribute for visitors. */
  public createList(): Promise<string[]> {
    return new ListProvisioner(this._rest).provision(TOUR_COMPLETIONS_LIST)
      .then((list: IListInfo) => {
        this._list = Promise.resolve(list);
        return this._rest.preparePerUserList(list.Id);
      });
  }

  private _rememberInBrowser(): void {
    try {
      window.localStorage.setItem(this._storageKey(), '1');
    } catch (e) {
      // storage blocked: the list still records it
    }
  }

  private _storageKey(): string {
    return seenStorageKey(this._webId, this._loginName, this._version);
  }
}
