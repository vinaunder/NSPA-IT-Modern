import { override } from '@microsoft/decorators';
import {
  BaseListViewCommandSet,
  Command,
  IListViewCommandSetListViewUpdatedParameters,
  IListViewCommandSetExecuteEventParameters
} from '@microsoft/sp-listview-extensibility';

import * as strings from 'NspaListFormsCommandSetStrings';
import { SpRestService, IContentTypeInfo, IContentTypeForms } from '../../common/SpRestService';

const LOG_SOURCE: string = 'NspaListFormsCommandSet';

/** Folder content types (0x0120…) have no item forms. */
const FOLDER_CONTENT_TYPE: string = '0x0120';

const CMD_NEW: string = 'NSPA_FORM_NEW';
const CMD_EDIT: string = 'NSPA_FORM_EDIT';
const CMD_DISPLAY: string = 'NSPA_FORM_DISPLAY';

export interface INspaListFormsCommandSetProperties { }

/**
 * New / Edit / Open buttons for the modern list experience, which ignores the content type
 * form URLs (NewFormUrl / EditFormUrl / DisplayFormUrl). The URLs are read from the list's own
 * content types, the same ones the NSPA Blazor Load web part writes, so there is one source of truth.
 *
 * The web part registers this Command Set on the lists it configures (list UserCustomAction); it is
 * not deployed to every list. When a list has no custom form URL, the buttons stay hidden.
 *
 * The target URL gets the same parameters SharePoint adds in the classic experience, so the Blazor
 * app reads them the same way in both: List={guid}, ID (Edit / Open) and Source (return URL).
 */
export default class NspaListFormsCommandSet extends BaseListViewCommandSet<INspaListFormsCommandSetProperties> {
  /** Form URLs of the first item content type that has one; undefined = nothing configured. */
  private _forms: IContentTypeForms | undefined;

  @override
  public onInit(): Promise<void> {
    const listId: string = this._listId();
    if (!listId) { return Promise.resolve(); }

    const rest: SpRestService = new SpRestService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    return rest.getListContentTypes(listId)
      .then((contentTypes: IContentTypeInfo[]) => {
        const configured: IContentTypeInfo[] = contentTypes.filter((ct: IContentTypeInfo) =>
          ct.Id && ct.Id.indexOf(FOLDER_CONTENT_TYPE) !== 0 && !!(ct.NewFormUrl || ct.EditFormUrl || ct.DisplayFormUrl));
        this._forms = configured.length ? configured[0] : undefined;
      })
      .catch((e: Error) => {
        // The list keeps working with its own forms
        console.error(`[${LOG_SOURCE}]`, e);
        this._forms = undefined;
      });
  }

  @override
  public onListViewUpdated(event: IListViewCommandSetListViewUpdatedParameters): void {
    const forms: IContentTypeForms = this._forms || {};
    const oneSelected: boolean = !!event.selectedRows && event.selectedRows.length === 1;
    this._setCommand(CMD_NEW, !!forms.NewFormUrl, strings.NewCommand);
    this._setCommand(CMD_EDIT, !!forms.EditFormUrl && oneSelected, strings.EditCommand);
    this._setCommand(CMD_DISPLAY, !!forms.DisplayFormUrl && oneSelected, strings.DisplayCommand);
  }

  @override
  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    if (!this._forms) { return; }
    const itemId: string = event.selectedRows && event.selectedRows.length
      ? String(event.selectedRows[0].getValueByName('ID'))
      : undefined;

    let formUrl: string;
    switch (event.itemId) {
      case CMD_NEW: formUrl = this._forms.NewFormUrl; break;
      case CMD_EDIT: formUrl = this._forms.EditFormUrl; break;
      case CMD_DISPLAY: formUrl = this._forms.DisplayFormUrl; break;
      default: return;
    }
    if (!formUrl) { return; }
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

  private _setCommand(id: string, visible: boolean, title: string): void {
    const command: Command = this.tryGetCommand(id);
    if (command) {
      command.visible = visible;
      command.title = title;
    }
  }

  private _listId(): string {
    const list: any = this.context.pageContext.list;
    return list && list.id ? String(list.id).replace(/[{}]/g, '') : '';
  }
}
