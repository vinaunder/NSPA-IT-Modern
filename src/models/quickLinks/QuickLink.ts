import { IListSchema, urlOf } from '../ListSchema';

/** List: Quick Links — web part "NSPA Quick links" (Figma 9:459). Title holds the link text. */

export type QuickLinkIcon = 'world' | 'file' | 'brief' | 'headset' | 'people' | 'shield' | 'calendar';

/** Icons from the Figma file (Icon / world, file, brief, headset, people, shield, calendar). */
export const QUICK_LINK_ICONS: QuickLinkIcon[] = ['world', 'file', 'brief', 'headset', 'people', 'shield', 'calendar'];

export interface IQuickLink {
  title: string;
  url: string;
  icon: QuickLinkIcon;
  /** Opens in a new tab (external systems such as ePortal / eBid). */
  newTab: boolean;
}

export const QUICK_LINK_FIELDS: { url: string; icon: string; newTab: string; sortOrder: string } = {
  url: 'NspaUrl',
  icon: 'NspaIcon',
  newTab: 'NspaNewTab',
  sortOrder: 'NspaSortOrder'
};

const F: typeof QUICK_LINK_FIELDS = QUICK_LINK_FIELDS;

export const QUICK_LINKS_LIST: IListSchema<IQuickLink> = {
  key: 'quickLinks',
  title: 'Quick Links',
  url: 'Lists/QuickLinks',
  baseTemplate: 100,
  fields: [
    { name: F.url, displayName: 'URL', type: 'URL', required: true },
    { name: F.icon, displayName: 'Icon', type: 'Choice', choices: QUICK_LINK_ICONS },
    { name: F.newTab, displayName: 'Open in a new tab', type: 'Boolean' },
    { name: F.sortOrder, displayName: 'Order', type: 'Number' }
  ],
  requiredFields: [F.url],
  select: ['Title', F.url, F.icon, F.newTab],
  orderBy: `${F.sortOrder} asc`,
  fromItem: (row: any): IQuickLink => ({
    title: row.Title || '',
    url: urlOf(row[F.url]) || '#',
    icon: QUICK_LINK_ICONS.indexOf(row[F.icon]) >= 0 ? row[F.icon] : 'file',
    newTab: !!row[F.newTab]
  })
};
