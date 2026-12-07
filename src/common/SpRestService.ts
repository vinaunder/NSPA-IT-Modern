import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';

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

export interface IViewInfo {
  Id: string;
  Title: string;
  ViewQuery: string;
}

export interface IPagedItems<T> {
  items: T[];
  /** Absolute URL of the next page (server continuation), if any. */
  nextLink?: string;
  /** Total item count of the list (ItemCount, not the filtered count). */
  totalCount?: number;
}

const ODATA_HEADERS: { [key: string]: string } = {
  'Accept': 'application/json;odata=nometadata',
  'odata-version': ''
};

export class SpRestService {
  constructor(private _client: SPHttpClient, private _webUrl: string) { }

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
      headers: { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'odata-version': '' },
      body: JSON.stringify(body)
    };
    return this._client.post(`${this._list(listId)}/items`, SPHttpClient.configurations.v1, options)
      .then((response: SPHttpClientResponse) => this._json(response));
  }

  /** The list at a server-relative URL (e.g. /sites/x/Lists/FAQ), or undefined when it does not exist. */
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

  /** Writes with odata=verbose (supported by every SharePoint Server version). MERGE updates an entity. */
  private _write(url: string, body: any, merge?: boolean): Promise<any> {
    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=verbose',
      'odata-version': ''
    };
    if (merge) { headers['X-HTTP-Method'] = 'MERGE'; headers['IF-MATCH'] = '*'; }
    return this._client.post(url, SPHttpClient.configurations.v1, { headers, body: JSON.stringify(body) })
      .then((response: SPHttpClientResponse) => merge || response.status === 204 ? response.ok ? undefined : this._json(response) : this._json(response));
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
