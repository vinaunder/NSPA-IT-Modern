/**
 * Contract every NSPA list model follows. One folder per list under src/models/:
 *  - the TypeScript shape the web part uses (e.g. IOpportunity);
 *  - the SharePoint columns (internal names, types) the list must have;
 *  - the mapping from a REST row to the model.
 *
 * The same definition drives the REST query ($select/$expand), the list
 * validation in the property pane, the documentation and the provisioning script.
 */

export type FieldType = 'Text' | 'Note' | 'Number' | 'Boolean' | 'DateTime' | 'Choice' | 'User' | 'URL';

export interface IFieldDefinition {
  /** Internal (static) name — what the code reads. Never rename it after creation. */
  name: string;
  /** Display name suggested when the column is created. */
  displayName: string;
  type: FieldType;
  required?: boolean;
  /** Index it on the list (needed for filters/sorting on lists above 5,000 items). */
  indexed?: boolean;
  choices?: string[];
  /** URL columns only: Picture format instead of Hyperlink. */
  picture?: boolean;
  /** DateTime columns only: date and time (default: date only). */
  includeTime?: boolean;
  description?: string;
}

/** Values the mapping may need, e.g. to build absolute URLs. */
export interface IMapContext {
  /** Absolute URL of the current web, e.g. https://intranet/sites/procurement */
  webUrl: string;
  /** Scheme + host, e.g. https://intranet */
  origin: string;
}

export interface IListSchema<T> {
  /** Stable key, also used as the mock name. */
  key: string;
  /** Title suggested when the list is created. */
  title: string;
  /** Web-relative URL suggested when the list is created. */
  url: string;
  /** 100 = custom list, 101 = document library. Used to create the list and to filter the property pane list picker. */
  baseTemplate: number;
  /**
   * Base templates the property pane list picker offers, when more than baseTemplate (e.g. NSPA List:
   * custom, contacts and task lists). baseTemplate is still the one used to create the list.
   */
  pickerTemplates?: number[];
  /** Columns besides the built-in ones (Title, ID, Modified...). */
  fields: IFieldDefinition[];
  /** Internal names a list must have to be accepted in the property pane. */
  requiredFields: string[];
  /** $select used to read the list (lookups as "Field/Title"). */
  select: string[];
  expand?: string[];
  /** Default $orderby. */
  orderBy?: string;
  /** Default $filter (keep an indexed column first). */
  filter?: string;
  fromItem(row: any, context: IMapContext): T;
}

// ---------------------------------------------------------------------------
// Helpers for mapping REST values (odata=nometadata)
// ---------------------------------------------------------------------------

/** Hyperlink/Picture column → URL. Accepts the {Url, Description} object or a plain string. */
export function urlOf(value: any): string {
  if (!value) { return undefined; }
  return typeof value === 'string' ? value : value.Url;
}

/** Hyperlink/Picture column → description (used as alt text for pictures). */
export function urlDescriptionOf(value: any): string {
  return value && typeof value === 'object' ? value.Description : undefined;
}

/** Person/lookup column expanded with /Title → display text. */
export function lookupTitleOf(value: any): string {
  return value && value.Title ? value.Title : '';
}

/** Text, Choice or Managed Metadata column → label. */
export function labelOf(value: any): string {
  if (!value) { return ''; }
  return typeof value === 'string' ? value : value.Label || '';
}

export function numberOf(value: any, fallback: number = 0): number {
  const n: number = typeof value === 'number' ? value : parseFloat(value);
  return isNaN(n) ? fallback : n;
}
