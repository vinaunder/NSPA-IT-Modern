import { IContentTypeInfo } from './SpRestService';

/**
 * Custom New / Edit / Display form URLs of a list ('' = SharePoint's own form). They live in the list's
 * content types (NewFormUrl / EditFormUrl / DisplayFormUrl), written by the NSPA Blazor Load web part.
 * The classic experience uses them directly; the NSPA List Forms Command Set and the NSPA grids read
 * them through this module, so every entry point opens the same forms with the same parameters.
 */
export interface IListFormUrls {
  newUrl?: string;
  editUrl?: string;
  displayUrl?: string;
}

/** Query string parameters of the custom forms, read by the Blazor app. */
export const FORM_PARAM_LIST: string = 'ListId';
export const FORM_PARAM_ITEM: string = 'ItemId';
export const FORM_PARAM_SOURCE: string = 'Source';

/** Folder content types (0x0120…) have no item forms. */
const FOLDER_CONTENT_TYPE: string = '0x0120';

/** '' for undefined / blank values. */
export function cleanUrl(value: string): string {
  return (value || '').trim();
}

/** Form URLs of the first item (non-folder) content type that has one; {} when none. */
export function formUrlsFromContentTypes(contentTypes: IContentTypeInfo[]): IListFormUrls {
  const configured: IContentTypeInfo[] = (contentTypes || []).filter((ct: IContentTypeInfo) =>
    ct.Id && ct.Id.indexOf(FOLDER_CONTENT_TYPE) !== 0
    && !!(cleanUrl(ct.NewFormUrl) || cleanUrl(ct.EditFormUrl) || cleanUrl(ct.DisplayFormUrl)));
  const ct: IContentTypeInfo = configured[0];
  return ct
    ? { newUrl: cleanUrl(ct.NewFormUrl), editUrl: cleanUrl(ct.EditFormUrl), displayUrl: cleanUrl(ct.DisplayFormUrl) }
    : {};
}

/**
 * Absolute URL of a custom form with the parameters the Blazor app reads: ListId (list GUID, no braces),
 * ItemId (Edit / Display) and Source (return URL).
 * Note: when the classic experience opens a content type form URL itself, SharePoint adds its own
 * List={guid} and ID parameters; the custom form links built here (modern Command Set, NSPA grids) use these.
 * formUrl can be absolute (https://…), server-relative (/sites/x/SitePages/EditItem.aspx) or relative
 * to the web (SitePages/EditItem.aspx or ~site/SitePages/EditItem.aspx).
 */
export function buildFormUrl(formUrl: string, webUrl: string, listId: string, itemId?: string | number, source?: string): string {
  const origin: string = webUrl.replace(/^(https?:\/\/[^\/]+).*$/, '$1');
  const target: string = cleanUrl(formUrl);
  let url: string = /^https?:\/\//i.test(target) ? target
    : target.charAt(0) === '/' ? origin + target
    : `${webUrl}/${target.replace(/^~site\//i, '')}`;

  const add: (name: string, value: string) => void = (name: string, value: string) => {
    url += (url.indexOf('?') > -1 ? '&' : '?') + name + '=' + encodeURIComponent(value);
  };
  add(FORM_PARAM_LIST, String(listId || '').replace(/[{}]/g, ''));
  if (itemId !== undefined && itemId !== null && itemId !== '') { add(FORM_PARAM_ITEM, String(itemId)); }
  add(FORM_PARAM_SOURCE, source || window.location.href);
  return url;
}

/** What the form helpers need to know about the list (ICellContext of the grid satisfies it). */
export interface IListFormContext {
  isLibrary: boolean;
  /** Server-relative URL of the list (undefined in mock mode). */
  listUrl?: string;
  /** Absolute URL of the web and list id, for the custom form URLs. */
  webUrl?: string;
  listId?: string;
  /** Custom forms set on the list's content types (NSPA Blazor Load); {} = SharePoint's own forms. */
  formUrls?: IListFormUrls;
}

function customForm(ctx: IListFormContext, url: string): boolean {
  return !!cleanUrl(url) && !!ctx.webUrl && !!ctx.listId;
}

/** Display form of an item: the custom one when the list has it, else SharePoint's (lists: DispForm.aspx, libraries: Forms/DispForm.aspx). */
export function displayFormUrl(itemId: number | string, ctx: IListFormContext, source?: string): string {
  const custom: string = ctx.formUrls && ctx.formUrls.displayUrl;
  if (customForm(ctx, custom)) { return buildFormUrl(custom, ctx.webUrl, ctx.listId, itemId, source); }
  if (!ctx.listUrl) { return undefined; }
  return ctx.isLibrary ? `${ctx.listUrl}/Forms/DispForm.aspx?ID=${itemId}` : `${ctx.listUrl}/DispForm.aspx?ID=${itemId}`;
}

/** Edit form of an item: the custom one when the list has it, else SharePoint's EditForm.aspx (undefined without a list). */
export function editFormUrl(itemId: number | string, ctx: IListFormContext, source?: string): string {
  const custom: string = ctx.formUrls && ctx.formUrls.editUrl;
  if (customForm(ctx, custom)) { return buildFormUrl(custom, ctx.webUrl, ctx.listId, itemId, source); }
  return ctx.listUrl ? `${ctx.listUrl}/EditForm.aspx?ID=${itemId}&Source=${encodeURIComponent(source || window.location.href)}` : undefined;
}

/** New form of the list: the custom one when the list has it, else SharePoint's NewForm.aspx (undefined without a list). */
export function newFormUrl(ctx: IListFormContext, source?: string): string {
  const custom: string = ctx.formUrls && ctx.formUrls.newUrl;
  if (customForm(ctx, custom)) { return buildFormUrl(custom, ctx.webUrl, ctx.listId, undefined, source); }
  return ctx.listUrl ? `${ctx.listUrl}/NewForm.aspx?Source=${encodeURIComponent(source || window.location.href)}` : undefined;
}
