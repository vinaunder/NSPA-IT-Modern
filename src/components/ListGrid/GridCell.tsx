import * as React from 'react';
import * as strings from 'NspaCommonStrings';

import styles from './ListGrid.module.scss';
import { IGridField, cellValue } from '../../common/grid/GridService';
import { IListFormUrls, buildFormUrl } from '../../common/listForms';
import { formatDate, htmlToText } from '../../common/format';
import { StatusBadge } from '../Pill/Pill';
import { FileTypeIcon } from '../FileTypeIcon/FileTypeIcon';

/** What a cell needs besides the row: where items open. */
export interface ICellContext {
  /** Name (libraries) or Title (lists). */
  primaryField: string;
  isLibrary: boolean;
  /** Server-relative URL of the list (undefined in mock mode). */
  listUrl?: string;
  /** Scheme + host, to turn FileRef into an absolute URL. */
  origin: string;
  /** Absolute URL of the web and list id, for the custom form URLs. */
  webUrl?: string;
  listId?: string;
  /** Custom forms set on the list's content types (NSPA Blazor Load); {} = SharePoint's own forms. */
  formUrls?: IListFormUrls;
}

/** Display form of an item: the custom one when the list has it, else SharePoint's (lists: DispForm.aspx, libraries: Forms/DispForm.aspx). */
export function displayFormUrl(row: any, ctx: ICellContext): string {
  const custom: string = ctx.formUrls && ctx.formUrls.displayUrl;
  if (custom && ctx.webUrl && ctx.listId) { return buildFormUrl(custom, ctx.webUrl, ctx.listId, row.Id); }
  if (!ctx.listUrl) { return undefined; }
  return ctx.isLibrary ? `${ctx.listUrl}/Forms/DispForm.aspx?ID=${row.Id}` : `${ctx.listUrl}/DispForm.aspx?ID=${row.Id}`;
}

/** Edit form of an item: the custom one when the list has it, else SharePoint's (lists only; undefined without a list). */
export function editFormUrl(row: any, ctx: ICellContext): string {
  const custom: string = ctx.formUrls && ctx.formUrls.editUrl;
  if (custom && ctx.webUrl && ctx.listId) { return buildFormUrl(custom, ctx.webUrl, ctx.listId, row.Id); }
  return ctx.listUrl ? `${ctx.listUrl}/EditForm.aspx?ID=${row.Id}&Source=${encodeURIComponent(window.location.href)}` : undefined;
}

/** New form of the list: the custom one when the list has it, else SharePoint's (undefined without a list). */
export function newFormUrl(ctx: ICellContext): string {
  const custom: string = ctx.formUrls && ctx.formUrls.newUrl;
  if (custom && ctx.webUrl && ctx.listId) { return buildFormUrl(custom, ctx.webUrl, ctx.listId); }
  return ctx.listUrl ? `${ctx.listUrl}/NewForm.aspx?Source=${encodeURIComponent(window.location.href)}` : undefined;
}

/** Multi-value columns come back as an array (nometadata) or { results } (verbose). */
function asArray(value: any): any[] {
  if (!value) { return []; }
  if (Array.isArray(value)) { return value; }
  return Array.isArray(value.results) ? value.results : [value];
}

function lookupText(value: any): string {
  return asArray(value).map((v: any) => v && (v.Title || v.Label || v.LookupValue) || '').filter((t: string) => !!t).join(', ');
}

/** 1234.5 → "1,234.5" */
function numberText(value: any): string {
  if (value === null || value === undefined || value === '') { return ''; }
  const parts: string[] = String(value).split('.');
  parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return parts.join('.');
}

/** URL of the item: the file for libraries, the display form (custom or SharePoint's) for lists. */
export function itemUrl(row: any, ctx: ICellContext): string {
  if (ctx.isLibrary) {
    const fileRef: string = row.FileRef || '';
    return fileRef.charAt(0) === '/' ? `${ctx.origin}${fileRef}` : fileRef || undefined;
  }
  return displayFormUrl(row, ctx);
}

/** Plain text of a cell (also used for tooltips). */
export function cellText(field: IGridField, row: any): string {
  const value: any = cellValue(row, field);
  switch (field.type) {
    case 'User': case 'UserMulti': case 'Lookup': case 'LookupMulti': case 'TaxonomyFieldTypeMulti':
      return lookupText(value);
    case 'TaxonomyFieldType':
      return value && typeof value === 'object' ? value.Label || '' : value || '';
    case 'MultiChoice':
      return asArray(value).join(', ');
    case 'DateTime':
      return formatDate(value);
    case 'Boolean':
      return value === true || value === 1 || value === '1' ? strings.GridYes : (value === false || value === 0 || value === '0' ? strings.GridNo : '');
    case 'Number': case 'Currency': case 'Counter': case 'Integer':
      return numberText(value);
    case 'URL':
      return value && typeof value === 'object' ? value.Description || value.Url || '' : value || '';
    case 'Note':
      return htmlToText(value || '');
    default:
      return value === null || value === undefined ? '' : String(value);
  }
}

/** Renders one cell according to the column type. Figma: NSPA / Modern list views · Grid (9:682). */
export function renderCell(field: IGridField, row: any, ctx: ICellContext): JSX.Element {
  const text: string = cellText(field, row);

  if (field.name === ctx.primaryField) {
    const url: string = itemUrl(row, ctx);
    return (
      <span className={styles.titleCell}>
        <FileTypeIcon fileType={ctx.isLibrary ? row.File_x0020_Type : undefined} />
        {url ? <a href={url} className={styles.titleLink}>{text}</a> : <span className={styles.titleText}>{text}</span>}
      </span>
    );
  }

  // Built-in "Checked Out To": an empty value means the file is checked in
  if (field.name === 'CheckoutUser') {
    return text
      ? <span title={`${strings.GridCheckedOut}: ${text}`}>{`${strings.GridCheckedOut} · ${text}`}</span>
      : <span>{strings.GridCheckedIn}</span>;
  }

  if (field.type === 'Choice' && text && /status/i.test(`${field.name} ${field.title}`)) {
    return <StatusBadge status={text} />;
  }

  if (field.type === 'URL') {
    const value: any = cellValue(row, field);
    const href: string = value && typeof value === 'object' ? value.Url : value;
    return href ? <a href={href} className={styles.cellLink}>{text}</a> : <span />;
  }

  if (field.type === 'Note') {
    return <span className={styles.noteCell} title={text}>{text.length > 140 ? `${text.slice(0, 140)}…` : text}</span>;
  }

  return <span title={text}>{text}</span>;
}

/** Column width by type, close to the Figma grid. */
export function columnWidth(field: IGridField, primaryField: string): { minWidth: number; maxWidth?: number } {
  if (field.name === primaryField) { return { minWidth: 220 }; }
  switch (field.type) {
    case 'Note': return { minWidth: 200, maxWidth: 320 };
    case 'User': case 'UserMulti': case 'Lookup': case 'LookupMulti': return { minWidth: 130, maxWidth: 180 };
    case 'DateTime': return { minWidth: 110, maxWidth: 126 };
    case 'Choice': return { minWidth: 96, maxWidth: 140 };
    case 'Boolean': return { minWidth: 60, maxWidth: 80 };
    case 'Number': case 'Currency': case 'Counter': case 'Integer': return { minWidth: 60, maxWidth: 100 };
    default: return { minWidth: 100, maxWidth: 220 };
  }
}
