import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';
import { SPComponentLoader } from '@microsoft/sp-loader';

/**
 * Thin SharePoint REST wrapper that only uses endpoints available on
 * SharePoint Server 2019 / SE (no Graph, no SharePoint Online-only APIs).
 */
export interface IListInfo {
  Id: string;
  Title: string;
}

export interface IFieldInfo {
  InternalName: string;
  Title: string;
  TypeAsString: string;
  Indexed: boolean;
}

export interface IColumnInfo {
  InternalName: string;
  Title: string;
  TypeAsString: string;
  ReadOnlyField: boolean;
  /** Choice / MultiChoice columns only. */
  Choices?: string[];
  /** Number columns shown as a percentage (Percentage="TRUE", e.g. task % Complete: 0.5 = 50 %). */
  Percentage?: boolean;
}

/** <CHOICE>a</CHOICE><CHOICE>b</CHOICE> → ['a', 'b'] (XML entities decoded). */
function choicesFromSchemaXml(schemaXml: string): string[] {
  if (!schemaXml || schemaXml.indexOf('<CHOICE>') < 0) { return undefined; }
  const decode: (v: string) => string = (v: string) => v
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, `'`).replace(/&amp;/g, '&');
  const choices: string[] = [];
  const pattern: RegExp = /<CHOICE>([\s\S]*?)<\/CHOICE>/g;
  let match: RegExpExecArray = pattern.exec(schemaXml);
  while (match) {
    choices.push(decode(match[1]));
    match = pattern.exec(schemaXml);
  }
  return choices;
}

/** "{ABC-…}" / "abc-…" → "abc-…" (REST returns GUIDs in different formats). */
export function normalizeGuid(value: any): string {
  return String(value || '').replace(/[{}]/g, '').toLowerCase();
}

export interface IViewInfo {
  Id: string;
  Title: string;
  ViewQuery: string;
}

/** Custom form URLs of a content type; SharePoint adds ?List=…&ID=…&Source=… when it opens them. */
export interface IContentTypeForms {
  NewFormUrl?: string;
  EditFormUrl?: string;
  DisplayFormUrl?: string;
}

export interface IContentTypeInfo extends IContentTypeForms {
  /** "0x0100…" */
  Id: string;
  Name: string;
}

export interface IPagedItems<T> {
  items: T[];
  /** Absolute URL of the next page (server continuation), if any. */
  nextLink?: string;
  /** Raw REST rows, same order as items (ListRepository maps items to the model and keeps these). */
  rows?: any[];
  /** Total item count of the list (ItemCount, not the filtered count). */
  totalCount?: number;
}

export interface ISearchRequest {
  /** KQL query, refinements included. */
  queryText: string;
  selectProperties: string[];
  startRow?: number;
  rowLimit?: number;
  /** e.g. "LastModifiedTime:descending"; empty = relevance. */
  sortList?: string;
}

export interface ISearchResponse {
  totalRows: number;
  rows: Array<{ [property: string]: string }>;
}

/** A page of the Site Pages library. */
export interface ISitePageInfo {
  /** Server-relative URL, e.g. /sites/procurement/SitePages/Services.aspx */
  url: string;
  title: string;
  /** Page description (modern pages); '' when the library has no Description column. */
  description: string;
}

/** Profile properties read by the NSPA components. */
export interface IUserProfileInfo {
  displayName: string;
  jobTitle: string;
  pictureUrl: string;
  email: string;
}

const ODATA_HEADERS: { [key: string]: string } = {
  'Accept': 'application/json;odata=nometadata',
  'odata-version': '3.0'
};

export class SpRestService {
  /** JSOM (SP.js) is loaded once per page, only when a discussion is created. */
  private static _jsom: Promise<any>;

  constructor(private _client: SPHttpClient, private _webUrl: string) { }

  /**
   * Creates a discussion (a folder with the Discussion content type) in a discussion board.
   * A plain REST item add would create a reply-type message, not the discussion folder, so this uses
   * JSOM: SP.Utilities.Utility.createNewDiscussion (available on SharePoint 2013 and later).
   * `bodyHtml` must already be escaped HTML (see textToHtml).
   */
  public createDiscussion(listId: string, title: string, bodyHtml: string, isQuestion: boolean): Promise<void> {
    return this._loadJsom().then((SP: any) => new Promise<void>((resolve: () => void, reject: (e: Error) => void) => {
      const ctx: any = new SP.ClientContext(this._webUrl);
      const list: any = ctx.get_web().get_lists().getById(listId);
      const item: any = SP.Utilities.Utility.createNewDiscussion(ctx, list, title);
      item.set_item('Body', bodyHtml);
      item.set_item('IsQuestion', isQuestion);
      item.update();
      ctx.executeQueryAsync(() => resolve(), (sender: any, args: any) => reject(new Error(args.get_message())));
    }));
  }

  public getLists(): Promise<IListInfo[]> {
    return this._get(`${this._webUrl}/_api/web/lists?$select=Id,Title&$filter=Hidden eq false&$orderby=Title`)
      .then((json: any) => json.value as IListInfo[]);
  }

  /** Server-relative URL of the list root folder, e.g. /sites/procurement/Lists/Opportunities */
  public getListUrl(listId: string): Promise<string> {
    return this._get(`${this._list(listId)}/RootFolder?$select=ServerRelativeUrl`)
      .then((json: any) => json.ServerRelativeUrl as string);
  }

  /** Returns the internal names from `required` that the list does not have. */
  public missingFields(listId: string, required: string[]): Promise<string[]> {
    return this._get(`${this._list(listId)}/fields?$select=InternalName`)
      .then((json: any) => {
        const names: string[] = (json.value as IFieldInfo[]).map((f: IFieldInfo) => f.InternalName);
        return required.filter((r: string) => names.indexOf(r) < 0);
      });
  }

  public getFields(listId: string): Promise<IFieldInfo[]> {
    const filter: string = `Hidden eq false and ReadOnlyField eq false or InternalName eq 'ID'`;
    return this._get(`${this._list(listId)}/fields?$select=InternalName,Title,TypeAsString,Indexed&$filter=${filter}`)
      .then((json: any) => json.value as IFieldInfo[]);
  }

  /**
   * Every visible column of a list, read-only ones included (Modified, Editor, Version…),
   * with the choices of Choice columns (parsed from SchemaXml, which every field type has).
   */
  public getColumns(listId: string): Promise<IColumnInfo[]> {
    const select: string = 'InternalName,Title,TypeAsString,ReadOnlyField,SchemaXml';
    return this._get(`${this._list(listId)}/fields?$select=${select}&$filter=Hidden eq false`)
      .then((json: any) => (json.value as any[]).map((f: any): IColumnInfo => ({
        InternalName: f.InternalName,
        Title: f.Title,
        TypeAsString: f.TypeAsString,
        ReadOnlyField: f.ReadOnlyField,
        Choices: choicesFromSchemaXml(f.SchemaXml),
        Percentage: /\sPercentage="TRUE"/i.test(f.SchemaXml || '')
      })));
  }

  /**
   * Uploads a file to a library folder (POST …/Files/add, SharePoint 2013 and later). Fails when a file
   * with the same name exists, so nothing is overwritten by accident.
   */
  public uploadFile(folderServerRelativeUrl: string, fileName: string, content: Blob, overwrite: boolean = false): Promise<void> {
    const quote: (v: string) => string = (v: string) => encodeURIComponent(v.replace(/'/g, `''`));
    const url: string = `${this._webUrl}/_api/web/GetFolderByServerRelativeUrl('${quote(folderServerRelativeUrl)}')`
      + `/Files/add(url='${quote(fileName)}',overwrite=${overwrite ? 'true' : 'false'})`;
    return this._client.post(url, SPHttpClient.configurations.v1, { headers: ODATA_HEADERS, body: content })
      .then((response: SPHttpClientResponse) => this._json(response))
      .then(() => undefined);
  }

  /**
   * Server-relative URL of this site's Site Assets library, created if missing
   * (ListCollection.EnsureSiteAssetsLibrary). Falls back to <web>/SiteAssets when that call is refused.
   */
  public ensureSiteAssetsFolder(): Promise<string> {
    const webPath: string = this._webUrl.replace(/^https?:\/\/[^\/]+/i, '').replace(/\/$/, '');
    const fallback: () => Promise<string> = () => this.getListByUrl(`${webPath}/SiteAssets`)
      .then((list: IListInfo) => {
        if (!list) { throw new Error('This site has no Site Assets library.'); }
        return this.getListUrl(list.Id);
      });
    return this._client.post(`${this._webUrl}/_api/web/lists/EnsureSiteAssetsLibrary`, SPHttpClient.configurations.v1, { headers: ODATA_HEADERS })
      .then((response: SPHttpClientResponse) => this._json(response))
      .then((list: any) => this.getListUrl(normalizeGuid(list.Id)))
      .catch(() => fallback());
  }

  /** Whether a file exists at a server-relative URL (same site collection). */
  public fileExists(serverRelativeUrl: string): Promise<boolean> {
    const url: string = `${this._webUrl}/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(serverRelativeUrl.replace(/'/g, `''`))}')?$select=Exists`;
    return this._client.get(url, SPHttpClient.configurations.v1, { headers: ODATA_HEADERS })
      .then((response: SPHttpClientResponse) => response.ok ? response.json().then((json: any) => json.Exists !== false) : false);
  }

  /** A value of the web's property bag (undefined when not set). Use keys without "_" (REST encodes it). */
  public getWebProperty(key: string): Promise<string> {
    return this._get(`${this._webUrl}/_api/web/AllProperties?$select=${key}`)
      .then((json: any) => json[key] as string);
  }

  /**
   * Writes a property bag value. REST cannot write AllProperties, so this uses JSOM
   * (web.get_allProperties().set_item + web.update), available on every SharePoint Server version.
   */
  public setWebProperty(key: string, value: string): Promise<void> {
    return this._loadJsom().then((SP: any) => new Promise<void>((resolve: () => void, reject: (e: Error) => void) => {
      const ctx: any = new SP.ClientContext(this._webUrl);
      const web: any = ctx.get_web();
      web.get_allProperties().set_item(key, value);
      web.update();
      ctx.executeQueryAsync(() => resolve(), (sender: any, args: any) => reject(new Error(args.get_message())));
    }));
  }

  /**
   * Applies a composed look (SP.Web.ApplyTheme): colour palette (.spcolor) and font scheme (.spfont)
   * from the site collection theme gallery. Server-relative URLs; empty background image.
   */
  public applyTheme(colorPaletteUrl: string, fontSchemeUrl: string, shareGenerated: boolean): Promise<void> {
    return this._write(`${this._webUrl}/_api/web/applytheme`, {
      colorPaletteUrl,
      fontSchemeUrl,
      backgroundImageUrl: null,
      shareGenerated
    }).then(() => undefined);
  }

  /** Updates writable SP.Web properties, e.g. SiteLogoUrl. */
  public updateWeb(properties: { [name: string]: any }): Promise<void> {
    const body: any = { __metadata: { type: 'SP.Web' } };
    Object.keys(properties).forEach((k: string) => { body[k] = properties[k]; });
    return this._write(`${this._webUrl}/_api/web`, body, true);
  }

  /** Direct subsites of this web. */
  public getSubwebs(): Promise<Array<{ Url: string; ServerRelativeUrl: string }>> {
    return this._get(`${this._webUrl}/_api/web/webs?$select=Url,ServerRelativeUrl`)
      .then((json: any) => json.value as Array<{ Url: string; ServerRelativeUrl: string }>);
  }

  public getViews(listId: string): Promise<IViewInfo[]> {
    return this._get(`${this._list(listId)}/views?$select=Id,Title,ViewQuery&$filter=Hidden eq false`)
      .then((json: any) => json.value as IViewInfo[]);
  }

  /**
   * Reads one page of items. Keep `filter` on an indexed column as the first
   * clause so lists above the 5,000-item threshold stay queryable.
   */
  public getItems<T>(listId: string, select: string[], options?: {
    expand?: string[]; filter?: string; orderBy?: string; top?: number;
  }): Promise<IPagedItems<T>> {
    const o: { expand?: string[]; filter?: string; orderBy?: string; top?: number } = options || {};
    const query: string[] = [`$select=${select.join(',')}`, `$top=${o.top || 25}`];
    if (o.expand && o.expand.length) { query.push(`$expand=${o.expand.join(',')}`); }
    if (o.filter) { query.push(`$filter=${encodeURIComponent(o.filter)}`); }
    if (o.orderBy) { query.push(`$orderby=${o.orderBy}`); }
    const itemsUrl: string = `${this._list(listId)}/items?${query.join('&')}`;

    return Promise.all([
      this.getPage<T>(itemsUrl),
      this._get(`${this._list(listId)}?$select=ItemCount`).then((json: any) => json.ItemCount as number)
    ]).then((results: [IPagedItems<T>, number]) => {
      const page: IPagedItems<T> = results[0];
      page.totalCount = results[1];
      return page;
    });
  }

  /** Follows a server continuation link returned by getItems. */
  public getPage<T>(url: string): Promise<IPagedItems<T>> {
    return this._get(url).then((json: any) => ({
      items: json.value as T[],
      nextLink: json['odata.nextLink'] || json['@odata.nextLink']
    }));
  }

  public addItem(listId: string, body: { [field: string]: any }): Promise<any> {
    const options: ISPHttpClientOptions = {
      headers: { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'odata-version': '3.0' },
      body: JSON.stringify(body)
    };
    return this._client.post(`${this._list(listId)}/items`, SPHttpClient.configurations.v1, options)
      .then((response: SPHttpClientResponse) => this._json(response));
  }

  /** The list at a server-relative URL (e.g. /sites/x/Lists/FAQ), or undefined when it does not exist. */
  /**
   * SharePoint Search (GET /_api/search/query, available on 2019 / SE). Rows come back as
   * { property: value } objects. Values are passed as KQL/strings: quotes are escaped here.
   */
  public search(request: ISearchRequest): Promise<ISearchResponse> {
    const quote: (v: string) => string = (v: string) => `'${encodeURIComponent(v.replace(/'/g, `''`))}'`;
    const query: string[] = [
      `querytext=${quote(request.queryText)}`,
      `selectproperties=${quote(request.selectProperties.join(','))}`,
      `startrow=${request.startRow || 0}`,
      `rowlimit=${request.rowLimit || 10}`,
      'trimduplicates=true',
      `clienttype=${quote('ContentSearchRegular')}`
    ];
    if (request.sortList) { query.push(`sortlist=${quote(request.sortList)}`); }
    return this._get(`${this._webUrl}/_api/search/query?${query.join('&')}`).then((json: any) => {
      // nometadata returns the object itself; verbose wraps it in d.query and arrays in .results
      const root: any = json && json.d ? json.d.query : json;
      const relevant: any = root && root.PrimaryQueryResult ? root.PrimaryQueryResult.RelevantResults : undefined;
      if (!relevant) { return { totalRows: 0, rows: [] }; }
      const list: (v: any) => any[] = (v: any) => !v ? [] : v.results || v;
      const rows: Array<{ [key: string]: string }> = list(relevant.Table && relevant.Table.Rows).map((row: any) => {
        const values: { [key: string]: string } = {};
        list(row.Cells).forEach((cell: any) => { values[cell.Key] = cell.Value; });
        return values;
      });
      return { totalRows: relevant.TotalRows || 0, rows };
    });
  }

  /**
   * Pages of this site's Site Pages library (folders left out), by title. Used by page pickers.
   * Empty when the site has no Site Pages library. Libraries without the Description column
   * (classic wiki pages) are read again without it.
   */
  public getSitePages(): Promise<ISitePageInfo[]> {
    return this._getSitePages(true).then((pages: ISitePageInfo[]) => pages || this._getSitePages(false))
      .then((pages: ISitePageInfo[]) => pages || []);
  }

  /**
   * User profile of an account (claims login, e.g. "i:0#.w|domain\\user"), from the User Profile
   * service (PeopleManager, available on 2019/SE). Rejects when the service or the profile is missing.
   */
  public getUserProfile(accountName: string): Promise<IUserProfileInfo> {
    const account: string = encodeURIComponent(accountName.replace(/'/g, "''"));
    return this._get(`${this._webUrl}/_api/SP.UserProfiles.PeopleManager/GetPropertiesFor(accountName=@v)?@v='${account}'`)
      .then((json: any): IUserProfileInfo => ({
        displayName: json.DisplayName || '',
        jobTitle: json.Title || '',
        pictureUrl: json.PictureUrl || '',
        email: json.Email || ''
      }));
  }

  public getListByUrl(serverRelativeUrl: string): Promise<IListInfo> {
    const url: string = `${this._webUrl}/_api/web/GetList(@u)?$select=Id,Title&@u='${encodeURIComponent(serverRelativeUrl.replace(/'/g, "''"))}'`;
    return this._client.get(url, SPHttpClient.configurations.v1, { headers: ODATA_HEADERS })
      .then((response: SPHttpClientResponse) => {
        if (response.status === 404 || response.status === 400) { return undefined; }
        return this._json(response) as Promise<IListInfo>;
      });
  }

  /**
   * Creates a list or library. The URL comes from the title at creation time, so it is
   * created as `urlName` (e.g. "SupplierRegistrationSteps") and then renamed to `title`.
   */
  public createList(urlName: string, title: string, baseTemplate: number, description: string): Promise<IListInfo> {
    return this._write(`${this._webUrl}/_api/web/lists`, {
      __metadata: { type: 'SP.List' }, BaseTemplate: baseTemplate, Title: urlName, Description: description, AllowContentTypes: true
    }).then((created: any) => {
      const list: IListInfo = { Id: created.Id, Title: urlName };
      if (title === urlName) { return list; }
      return this._write(this._list(list.Id), { __metadata: { type: 'SP.List' }, Title: title }, true)
        .then(() => ({ Id: list.Id, Title: title }));
    });
  }

  /** Adds a column from its schema XML; it goes to the default content type and the default view. */
  public createFieldAsXml(listId: string, schemaXml: string): Promise<void> {
    // SP.AddFieldOptions: AddToDefaultContentType (1) | AddFieldInternalNameHint (8) | AddFieldToDefaultView (16)
    return this._write(`${this._list(listId)}/fields/createfieldasxml`, {
      parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: schemaXml, Options: 25 }
    }).then(() => undefined);
  }

  public setFieldIndexed(listId: string, internalName: string): Promise<void> {
    return this._write(`${this._list(listId)}/fields/getbyinternalnameortitle('${internalName}')`,
      { __metadata: { type: 'SP.Field' }, Indexed: true }, true).then(() => undefined);
  }

  /** Content types of a list, with their form URLs ('' = SharePoint's default form). */
  public getListContentTypes(listId: string): Promise<IContentTypeInfo[]> {
    return this._get(`${this._list(listId)}/contenttypes?$select=Id,Name,NewFormUrl,EditFormUrl,DisplayFormUrl`)
      .then((json: any) => (json.value || []).map((ct: any) => ({
        Id: ct.Id && ct.Id.StringValue,
        Name: ct.Name,
        NewFormUrl: ct.NewFormUrl || '',
        EditFormUrl: ct.EditFormUrl || '',
        DisplayFormUrl: ct.DisplayFormUrl || ''
      })));
  }

  /** Sets the New / Edit / Display form URLs of one list content type (only the properties given). */
  public updateContentTypeForms(listId: string, contentTypeId: string, forms: IContentTypeForms): Promise<void> {
    return this._write(`${this._list(listId)}/contenttypes('${contentTypeId}')`,
      { __metadata: { type: 'SP.ContentType' }, ...forms }, true).then(() => undefined);
  }

  /**
   * Registers a SPFx extension (e.g. a ListView Command Set) on one list only, as a list
   * UserCustomAction (REST, SharePoint 2019 / SE). Does nothing when the list already has it.
   */
  /**
   * Makes sure the site collection (SP.Site UserCustomActions, applied to every web, subsites created later
   * included) runs an Application Customizer with exactly these properties: adds it, or updates the
   * properties of the existing one. Resolves true when something was written. Needs Manage Web on the root web
   * (Site Collection Administrator on some farms).
   */
  public ensureSiteCustomizer(componentId: string, title: string, properties: string): Promise<boolean> {
    const actions: string = `${this._webUrl}/_api/site/UserCustomActions`;
    return this._siteCustomizers(componentId).then((existing: any[]) => {
      const current: any = existing[0];
      if (current && current.ClientSideComponentProperties === properties) { return false; }
      if (current) {
        return this._write(`${actions}('${current.Id}')`,
          { __metadata: { type: 'SP.UserCustomAction' }, ClientSideComponentProperties: properties }, true).then(() => true);
      }
      return this._write(actions, {
        __metadata: { type: 'SP.UserCustomAction' },
        Title: title,
        Name: title,
        Location: 'ClientSideExtension.ApplicationCustomizer',
        ClientSideComponentId: componentId,
        ClientSideComponentProperties: properties
      }).then(() => true);
    });
  }

  /** Removes the site collection registrations of a customizer (see ensureSiteCustomizer). Resolves how many. */
  public removeSiteCustomizer(componentId: string): Promise<number> {
    return this._siteCustomizers(componentId).then((existing: any[]) => Promise.all(existing.map((a: any) =>
      this._client.post(`${this._webUrl}/_api/site/UserCustomActions('${a.Id}')`, SPHttpClient.configurations.v1, {
        headers: { 'Accept': 'application/json;odata=nometadata', 'odata-version': '3.0', 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' }
      }).then((response: SPHttpClientResponse) => {
        if (!response.ok) { return this._json(response); }
      })
    )).then(() => existing.length));
  }

  /** Whether a web-scoped feature is active on the root web of the site collection. */
  public isRootWebFeatureActive(featureId: string): Promise<boolean> {
    return this._get(`${this._webUrl}/_api/site/RootWeb/Features?$select=DefinitionId`)
      .then((json: any) => (json.value || []).some((f: any) => normalizeGuid(f.DefinitionId) === normalizeGuid(featureId)));
  }

  private _siteCustomizers(componentId: string): Promise<any[]> {
    const wanted: string = normalizeGuid(componentId);
    return this._get(`${this._webUrl}/_api/site/UserCustomActions?$select=Id,ClientSideComponentId,ClientSideComponentProperties`)
      .then((json: any) => (json.value || []).filter((a: any) => normalizeGuid(a.ClientSideComponentId) === wanted));
  }

  public ensureListExtension(listId: string, componentId: string, location: string, title: string): Promise<void> {
    const actions: string = `${this._list(listId)}/UserCustomActions`;
    return this._get(`${actions}?$select=Id,ClientSideComponentId`)
      .then((json: any) => {
        const wanted: string = normalizeGuid(componentId);
        const exists: boolean = (json.value || []).some((a: any) => normalizeGuid(a.ClientSideComponentId) === wanted);
        if (exists) { return undefined; }
        return this._write(actions, {
          __metadata: { type: 'SP.UserCustomAction' },
          Title: title,
          Location: location,
          ClientSideComponentId: componentId
        }).then(() => undefined);
      });
  }

  /** SharePoint user id of the current user (e.g. to filter on AuthorId). */
  public getCurrentUserId(): Promise<number> {
    return this._get(`${this._webUrl}/_api/web/currentuser?$select=Id`).then((json: any) => json.Id as number);
  }

  /**
   * Prepares a list where every user keeps their own items (e.g. NSPA Tour Completions):
   *  1. item-level permissions: users read and edit only the items they created;
   *  2. own permissions, with Contribute for the site visitors (members and owners keep theirs).
   * Each step is tried on its own; the result lists the steps that failed, to finish by hand.
   */
  public preparePerUserList(listId: string): Promise<string[]> {
    const failed: string[] = [];
    const list: string = this._list(listId);
    const security: Promise<void> = this._write(list, { __metadata: { type: 'SP.List' }, ReadSecurity: 2, WriteSecurity: 2 }, true)
      .catch(() => { failed.push('itemLevelPermissions'); });
    return security
      .then(() => Promise.all([
        this._get(`${this._webUrl}/_api/web/associatedvisitorgroup?$select=Id`),
        this._get(`${this._webUrl}/_api/web/roledefinitions/getbytype(3)?$select=Id`) // 3 = Contributor
      ]))
      .then((results: any[]) => {
        const visitors: number = results[0] && results[0].Id;
        const contribute: number = results[1] && results[1].Id;
        if (!visitors || !contribute) { throw new Error('No visitors group or Contribute level'); }
        return this._write(`${list}/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)`, {})
          .then(() => this._write(`${list}/roleassignments/addroleassignment(principalid=${visitors},roledefid=${contribute})`, {}));
      })
      .catch(() => { failed.push('visitorsContribute'); })
      .then(() => failed);
  }

  /** Writes with odata=verbose (supported by every SharePoint Server version). MERGE updates an entity. */
  private _write(url: string, body: any, merge?: boolean): Promise<any> {
    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=verbose',
      'odata-version': '3.0'
    };
    if (merge) { headers['X-HTTP-Method'] = 'MERGE'; headers['IF-MATCH'] = '*'; }
    return this._client.post(url, SPHttpClient.configurations.v1, { headers, body: JSON.stringify(body) })
      .then((response: SPHttpClientResponse) => merge || response.status === 204 ? response.ok ? undefined : this._json(response) : this._json(response));
  }

  /**
   * Replies to a discussion (JSOM: SP.Utilities.Utility.createNewDiscussionReply, which sets the
   * folder, ParentItemID and threading like the board's own form). `bodyHtml` must be escaped HTML.
   */
  public createDiscussionReply(listId: string, discussionId: number, bodyHtml: string): Promise<void> {
    return this._loadJsom().then((SP: any) => new Promise<void>((resolve: () => void, reject: (e: Error) => void) => {
      const ctx: any = new SP.ClientContext(this._webUrl);
      const parent: any = ctx.get_web().get_lists().getById(listId).getItemById(discussionId);
      const reply: any = SP.Utilities.Utility.createNewDiscussionReply(ctx, parent);
      reply.set_item('Body', bodyHtml);
      reply.update();
      ctx.executeQueryAsync(() => resolve(), (sender: any, args: any) => reject(new Error(args.get_message())));
    }));
  }

  /** init.js → MicrosoftAjax.js → SP.Runtime.js → SP.js from the farm's _layouts (Microsoft's SPFx + JSOM pattern). */
  private _loadJsom(): Promise<any> {
    if (!SpRestService._jsom) {
      const layouts: string = `${this._webUrl}/_layouts/15`;
      SpRestService._jsom = SPComponentLoader.loadScript(`${layouts}/init.js`, { globalExportsName: '$_global_init' })
        .then(() => SPComponentLoader.loadScript(`${layouts}/MicrosoftAjax.js`, { globalExportsName: 'Sys' }))
        .then(() => SPComponentLoader.loadScript(`${layouts}/SP.Runtime.js`, { globalExportsName: 'SP' }))
        .then(() => SPComponentLoader.loadScript(`${layouts}/SP.js`, { globalExportsName: 'SP' }))
        .then(() => (window as any).SP)
        .catch((e: Error) => {
          SpRestService._jsom = undefined; // allow a retry
          throw e;
        });
    }
    return SpRestService._jsom;
  }

  /** undefined when the query is rejected (no library, or no Description column). */
  private _getSitePages(withDescription: boolean): Promise<ISitePageInfo[]> {
    const webPath: string = this._webUrl.replace(/^https?:\/\/[^\/]+/i, '').replace(/\/$/, '');
    const library: string = encodeURIComponent(`${webPath}/SitePages`.replace(/'/g, "''"));
    const select: string = `Id,Title,FileRef,FileLeafRef${withDescription ? ',Description' : ''}`;
    const url: string = `${this._webUrl}/_api/web/GetList(@u)/items?$select=${select}`
      + `&$filter=FSObjType eq 0&$orderby=Title&$top=500&@u='${library}'`;
    return this._client.get(url, SPHttpClient.configurations.v1, { headers: ODATA_HEADERS })
      .then((response: SPHttpClientResponse) => {
        if (response.status === 404 || response.status === 400) { return undefined; }
        return this._json(response);
      })
      .then((json: any) => json && (json.value as any[]).map((row: any): ISitePageInfo => ({
        url: row.FileRef,
        // A page without a title shows its file name, as SharePoint does
        title: row.Title || String(row.FileLeafRef || '').replace(/\.aspx$/i, ''),
        description: row.Description || ''
      })));
  }

  private _list(listId: string): string {
    return `${this._webUrl}/_api/web/lists(guid'${listId}')`;
  }

  private _get(url: string): Promise<any> {
    return this._client.get(url, SPHttpClient.configurations.v1, { headers: ODATA_HEADERS })
      .then((response: SPHttpClientResponse) => this._json(response));
  }

  private _json(response: SPHttpClientResponse): Promise<any> {
    if (!response.ok) {
      return response.text().then((text: string) => {
        throw new Error(`SharePoint returned ${response.status}: ${text}`);
      });
    }
    return response.json();
  }
}
