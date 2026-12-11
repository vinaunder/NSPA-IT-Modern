import { override } from '@microsoft/decorators';
import {
  BaseListViewCommandSet,
  Command,
  IListViewCommandSetListViewUpdatedParameters,
  IListViewCommandSetExecuteEventParameters
} from '@microsoft/sp-listview-extensibility';

import * as strings from 'NspaListFormsCommandSetStrings';
import { SpRestService, IContentTypeInfo } from '../../common/SpRestService';
import { IListFormUrls, buildFormUrl, cleanUrl, formUrlsFromContentTypes } from '../../common/listForms';

const LOG_SOURCE: string = 'NspaListFormsCommandSet';

const CMD_NEW: string = 'NSPA_FORM_NEW';
const CMD_EDIT: string = 'NSPA_FORM_EDIT';
const CMD_DISPLAY: string = 'NSPA_FORM_DISPLAY';

/**
 * Classes on <html> while this list has Blazor forms: nspa-modern.css (the documented exception in
 * CLAUDE.md §3) hides SharePoint's own New / Edit buttons only under these classes.
 */
const HTML_CLASS_NEW: string = 'nspa-forms-new';
const HTML_CLASS_EDIT: string = 'nspa-forms-edit';

/** No ClientSideComponentProperties: the URLs come from the list's content types. */
export interface INspaListFormsCommandSetProperties { }

/**
 * New / Edit / Open buttons for the modern list experience, which ignores the content type
 * form URLs (NewFormUrl / EditFormUrl / DisplayFormUrl).
 *
 * The NSPA Blazor Load web part registers this Command Set on the lists it configures (list
 * UserCustomAction); it is not deployed to every list. The URLs are read from the list's own
 * content types (first item content type that has one), the same ones the web part writes and the
 * classic experience uses, so there is one source of truth. An empty URL hides its button, and
 * <html> gets nspa-forms-new / nspa-forms-edit only for the URLs found.
 *
 * Reading the URLs and building the target URL (List={guid}, ID, Source) is shared with the NSPA
 * grids in src/common/listForms.ts.
 */
export default class NspaListFormsCommandSet extends BaseListViewCommandSet<INspaListFormsCommandSetProperties> {
  /** URLs read from the list's content types. */
  private _urls: IListFormUrls = {};

  @override
  public onInit(): Promise<void> {
    return this._urlsFromContentTypes().then((urls: IListFormUrls) => {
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

    window.location.href = buildFormUrl(formUrl, this.context.pageContext.web.absoluteUrl, this._listId(),
      event.itemId === CMD_NEW ? undefined : itemId);
  }

  /** Form URLs of the first item (non-folder) content type that has one; {} when none or on error. */
  private _urlsFromContentTypes(): Promise<IListFormUrls> {
    const listId: string = this._listId();
    if (!listId) { return Promise.resolve({}); }
    const rest: SpRestService = new SpRestService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    return rest.getListContentTypes(listId)
      .then((contentTypes: IContentTypeInfo[]) => formUrlsFromContentTypes(contentTypes))
      .catch((e: Error) => {
        // The list keeps working with its own forms
        console.error(`[${LOG_SOURCE}]`, e);
        return {};
      });
  }

  /** Configured URL of a command ('' when there is none). */
  private _url(commandId: string): string {
    const p: IListFormUrls = this._urls || {};
    const value: string = commandId === CMD_NEW ? p.newUrl
      : commandId === CMD_EDIT ? p.editUrl
      : commandId === CMD_DISPLAY ? p.displayUrl
      : '';
    return cleanUrl(value);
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
