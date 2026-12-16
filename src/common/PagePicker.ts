import * as React from 'react';
import { Environment, EnvironmentType } from '@microsoft/sp-core-library';
import { IPropertyPaneField, PropertyPaneLabel } from '@microsoft/sp-webpart-base';
import { PropertyFieldMultiSelect } from '@pnp/spfx-property-controls/lib/PropertyFieldMultiSelect';
import { PropertyFieldOrder } from '@pnp/spfx-property-controls/lib/PropertyFieldOrder';
import * as strings from 'NspaCommonStrings';

import { SpRestService, ISitePageInfo } from './SpRestService';

/** What the picker needs from its web part. */
export interface IPagePickerHost {
  /** Web part properties; the picked pages (server-relative URLs, in display order) are stored in `pages`. */
  properties: { pages?: string[] };
  /** Pages used in the local workbench, where there is no Site Pages library. */
  mockPages: () => ISitePageInfo[];
  /** Called when the pages are loaded: render again and refresh the open property pane. */
  onLoaded: () => void;
}

/** "/sites/x/SitePages/A%20b.aspx" → "/sites/x/sitepages/a b.aspx", to compare page URLs. */
export function normalizePagePath(url: string): string {
  let path: string = String(url || '').replace(/^https?:\/\/[^\/]+/i, '').split(/[?#]/)[0];
  try { path = decodeURIComponent(path); } catch (e) { /* keep it encoded */ }
  return path.toLowerCase();
}

/**
 * "Pages" + "Page order" for the property pane: the site's Site Pages in PnP PropertyFieldMultiSelect,
 * the picked ones reordered with PnP PropertyFieldOrder (same pattern as the grid ColumnPicker).
 * Used by NSPA In this branch and NSPA Services and tools.
 */
export class PagePicker {
  /** Pages of the site (undefined while loading). */
  private _sitePages: ISitePageInfo[];
  private _error: boolean;

  constructor(private _rest: SpRestService, private _host: IPagePickerHost) { }

  public static get isLocal(): boolean {
    return Environment.type === EnvironmentType.Local;
  }

  public get isLoaded(): boolean { return !!this._sitePages; }

  public get hasError(): boolean { return this._error; }

  /** Reads the site's pages (the mock ones in the local workbench). */
  public load(): void {
    this._error = false;
    const load: Promise<ISitePageInfo[]> = PagePicker.isLocal ? Promise.resolve(this._host.mockPages()) : this._rest.getSitePages();
    load
      .then((pages: ISitePageInfo[]) => { this._sitePages = pages; })
      .catch(() => { this._sitePages = []; this._error = true; })
      .then(() => this._host.onLoaded());
  }

  /** Call from onPropertyPaneConfigurationStart: retries after an error (pages may have been added since). */
  public onPaneOpened(): void {
    if (this._error) { this.load(); }
  }

  /**
   * Picked pages that still exist, in the stored order (deleted or renamed pages are left out).
   * In the local workbench, nothing picked = every mock page.
   */
  public picked(): ISitePageInfo[] {
    if (!this._sitePages) { return []; }
    const picked: string[] = this._host.properties.pages || [];
    if (!picked.length && PagePicker.isLocal) { return this._sitePages.slice(); }
    const pages: ISitePageInfo[] = [];
    picked.forEach((url: string) => {
      const page: ISitePageInfo = this._sitePages.filter((p: ISitePageInfo) => normalizePagePath(p.url) === normalizePagePath(url))[0];
      if (page) { pages.push(page); }
    });
    return pages;
  }

  /** Status text while loading / on error; undefined once the pages are there. */
  public status(): string {
    if (!this._sitePages) { return strings.Loading; }
    return this._error ? strings.PagesLoadError : undefined;
  }

  public fields(label?: string): IPropertyPaneField<any>[] {
    const status: string = this.status() || (this._sitePages.length ? undefined : strings.PagesNoSitePages);
    if (status) { return [PropertyPaneLabel('pagesState', { text: status })]; }

    const picked: string[] = this._host.properties.pages || [];
    const titleOf: (url: string) => string = (url: string) => {
      const page: ISitePageInfo = this._sitePages.filter((p: ISitePageInfo) => p.url === url)[0];
      return page ? page.title : url;
    };
    const fields: IPropertyPaneField<any>[] = [
      PropertyFieldMultiSelect('pages', {
        key: 'pages',
        label: label || strings.PagesLabel,
        options: this._sitePages.map((p: ISitePageInfo) => ({ key: p.url, text: p.title })),
        selectedKeys: picked
      }),
      PropertyPaneLabel('pagesHelp', { text: strings.PagesHelp })
    ];
    if (picked.length > 1) {
      fields.push(PropertyFieldOrder('pages', {
        key: 'pagesOrder',
        label: strings.PagesOrderLabel,
        items: picked.slice(),
        onRenderItem: (url: string) => React.createElement('span', {}, titleOf(url)),
        properties: this._host.properties,
        // The control stores the new order and reports it to SPFx, which calls onPropertyPaneFieldChanged
        onPropertyChange: () => undefined
      }));
    }
    return fields;
  }
}
