import { override } from '@microsoft/decorators';
import {
  BaseListViewCommandSet,
  Command,
  IListViewCommandSetListViewUpdatedParameters,
  IListViewCommandSetExecuteEventParameters
} from '@microsoft/sp-listview-extensibility';

import * as strings from 'NspaListFormsCommandSetStrings';
import { SpRestService, IContentTypeInfo } from '../../common/SpRestService';

const LOG_SOURCE: string = 'NspaListFormsCommandSet';

/** Folder content types (0x0120…) have no item forms. */
const FOLDER_CONTENT_TYPE: string = '0x0120';

const CMD_NEW: string = 'NSPA_FORM_NEW';
const CMD_EDIT: string = 'NSPA_FORM_EDIT';
const CMD_DISPLAY: string = 'NSPA_FORM_DISPLAY';

/**
 * Classes on <html> while this list has Blazor forms: nspa-modern.css (the documented exception in
 * CLAUDE.md §3) hides SharePoint's own New / Edit buttons only under these classes.
 */
const HTML_CLASS_NEW: string = 'nspa-forms-new';
const HTML_CLASS_EDIT: string = 'nspa-forms-edit';

/** ClientSideComponentProperties written by the NSPA Blazor Load web part ('' = no button). */
export interface INspaListFormsCommandSetProperties {
  newUrl?: string;
  editUrl?: string;
  displayUrl?: string;
}

/** '' for undefined / blank values. */
function clean(value: string): string {
  return (value || '').trim();
}

/**
 * New / Edit / Open buttons for the modern list experience, which ignores the content type
 * form URLs (NewFormUrl / EditFormUrl / DisplayFormUrl).
 *
 * The NSPA Blazor Load web part registers this Command Set on the lists it configures (list
 * UserCustomAction) and passes the URLs as its properties; it is not deployed to every list.
 * Lists registered before the properties existed (no "Apply" since): the URLs come from the first
 * item content type that has one, which the web part wrote too. An empty URL hides its button.
 *
 * The target URL gets the same parameters SharePoint adds in the classic experience, so the Blazor
 * app reads them the same way in both: List={guid}, ID (Edit / Open) and Source (return URL).
 */
export default class NspaListFormsCommandSet extends BaseListViewCommandSet<INspaListFormsCommandSetProperties> {
  /** URLs in use: the properties, or the content type fallback. */
  private _urls: INspaListFormsCommandSetProperties = {};

  @override
  public onInit(): Promise<void> {
    const p: INspaListFormsCommandSetProperties = this.properties || {};
    const fromProperties: boolean = !!(clean(p.newUrl) || clean(p.editUrl) || clean(p.displayUrl));
    const load: Promise<INspaListFormsCommandSetProperties> = fromProperties
      ? Promise.resolve(p)
      : this._urlsFromContentTypes();
    return load.then((urls: INspaListFormsCommandSetProperties) => {
      this._urls = urls || {};
      this._toggleHtmlClass(HTML_CLASS_NEW, !!this._url(CMD_NEW));
      this._toggleHtmlClass(HTML_CLASS_EDIT, !!this._url(CMD_EDIT));
    });
  }

  @override
  public onDispose(): void {
    // Leaving the list (partial navigation): the next list shows its own buttons again
    this._toggleHtmlClass(HTML_CLASS_NEW, false);
    this._toggleHtmlClass(HTML_CLASS_EDIT, false);
  }

  @override
  public onListViewUpdated(event: IListViewCommandSetListViewUpdatedParameters): void {
    const oneSelected: boolean = !!event.selectedRows && event.selectedRows.length === 1;
    this._setCommand(CMD_NEW, !!this._url(CMD_NEW), strings.NewCommand);
    this._setCommand(CMD_EDIT, !!this._url(CMD_EDIT) && oneSelected, strings.EditCommand);
    this._setCommand(CMD_DISPLAY, !!this._url(CMD_DISPLAY) && oneSelected, strings.DisplayCommand);
  }

  @override
  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    const formUrl: string = this._url(event.itemId);
    if (!formUrl) { return; }
    const itemId: string = event.selectedRows && event.selectedRows.length
      ? String(event.selectedRows[0].getValueByName('ID'))
      : undefined;

    window.location.href = this._buildUrl(formUrl, event.itemId === CMD_NEW ? undefined : itemId);
  }

  /**
   * formUrl can be absolute (https://…), server-relative (/sites/x/SitePages/EditItem.aspx) or
   * relative to the web (SitePages/EditItem.aspx), like the content type properties.
   */
  private _buildUrl(formUrl: string, itemId?: string): string {
    const webUrl: string = this.context.pageContext.web.absoluteUrl;
    const origin: string = webUrl.replace(/^(https?:\/\/[^\/]+).*$/, '$1');
    let url: string = /^https?:\/\//i.test(formUrl) ? formUrl
      : formUrl.charAt(0) === '/' ? origin + formUrl
      : `${webUrl}/${formUrl.replace(/^~site\//i, '')}`;

    const add: (name: string, value: string) => void = (name: string, value: string) => {
      url += (url.indexOf('?') > -1 ? '&' : '?') + name + '=' + encodeURIComponent(value);
    };
    add('List', `{${this._listId()}}`);
    if (itemId) { add('ID', itemId); }
    add('Source', window.location.href);
    return url;
  }

  /** Fallback for lists registered without properties: form URLs of the first item content type that has one. */
  private _urlsFromContentTypes(): Promise<INspaListFormsCommandSetProperties> {
    const listId: string = this._listId();
    if (!listId) { return Promise.resolve({}); }
    const rest: SpRestService = new SpRestService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    return rest.getListContentTypes(listId)
      .then((contentTypes: IContentTypeInfo[]) => {
        const configured: IContentTypeInfo[] = contentTypes.filter((ct: IContentTypeInfo) =>
          ct.Id && ct.Id.indexOf(FOLDER_CONTENT_TYPE) !== 0 && !!(ct.NewFormUrl || ct.EditFormUrl || ct.DisplayFormUrl));
        const ct: IContentTypeInfo = configured[0];
        return ct ? { newUrl: ct.NewFormUrl, editUrl: ct.EditFormUrl, displayUrl: ct.DisplayFormUrl } : {};
      })
      .catch((e: Error) => {
        // The list keeps working with its own forms
        console.error(`[${LOG_SOURCE}]`, e);
        return {};
      });
  }

  /** Configured URL of a command ('' when there is none). */
  private _url(commandId: string): string {
    const p: INspaListFormsCommandSetProperties = this._urls || {};
    const value: string = commandId === CMD_NEW ? p.newUrl
      : commandId === CMD_EDIT ? p.editUrl
      : commandId === CMD_DISPLAY ? p.displayUrl
      : '';
    return clean(value);
  }

  private _setCommand(id: string, visible: boolean, title: string): void {
    const command: Command = this.tryGetCommand(id);
    if (command) {
      command.visible = visible;
      command.title = title;
    }
  }

  /** className instead of classList: same approach as the NSPA Theme customizer (IE11 / SVG safe). */
  private _toggleHtmlClass(name: string, on: boolean): void {
    const root: HTMLElement = document.documentElement;
    const classes: string[] = (root.className || '').split(/\s+/).filter((c: string) => !!c && c !== name);
    if (on) { classes.push(name); }
    root.className = classes.join(' ');
  }

  private _listId(): string {
    const list: any = this.context.pageContext.list;
    return list && list.id ? String(list.id).replace(/[{}]/g, '') : '';
  }
}
