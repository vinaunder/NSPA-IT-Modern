import { IListSchema, urlOf, numberOf } from '../ListSchema';

/**
 * List: Global Navigation — read by the Application Customizer (modern pages) and by
 * nspa-navigation.js in the master page (classic pages). One list for the whole intranet,
 * kept in one site (by default the root site: "/").
 */

export type NavigationArea = 'Global navigation' | 'Footer';

export interface INavigationItem {
  id: number;
  title: string;
  url: string;
  area: NavigationArea;
  /** Title of the parent item (same area). Empty = top level. */
  parent?: string;
  order: number;
}

/** Link tree used by the chrome ("Departments ▾" has children). */
export interface INavLink {
  title: string;
  url: string;
  children?: INavLink[];
}

export const NAVIGATION_FIELDS: { url: string; area: string; parent: string; sortOrder: string } = {
  url: 'NspaUrl',
  area: 'NspaArea',
  parent: 'NspaParent',
  sortOrder: 'NspaSortOrder'
};

const F: typeof NAVIGATION_FIELDS = NAVIGATION_FIELDS;

export const NAVIGATION_LIST: IListSchema<INavigationItem> = {
  key: 'navigation',
  title: 'Global Navigation',
  url: 'Lists/GlobalNavigation',
  baseTemplate: 100,
  fields: [
    { name: F.url, displayName: 'URL', type: 'URL', required: true },
    { name: F.area, displayName: 'Area', type: 'Choice', required: true, indexed: true, choices: ['Global navigation', 'Footer'] },
    { name: F.parent, displayName: 'Parent', type: 'Text', description: 'Title of the parent item (empty = top level)' },
    { name: F.sortOrder, displayName: 'Order', type: 'Number' }
  ],
  requiredFields: [F.url, F.area],
  select: ['Id', 'Title', F.url, F.area, F.parent, F.sortOrder],
  orderBy: `${F.sortOrder} asc`,
  fromItem: (row: any): INavigationItem => ({
    id: row.Id,
    title: row.Title,
    url: urlOf(row[F.url]) || '#',
    area: row[F.area],
    parent: row[F.parent] || undefined,
    order: numberOf(row[F.sortOrder])
  })
};

/** Only relative, http(s) and in-page links: list content must never inject javascript: URLs. */
export function safeUrl(url: string): string {
  return /^(https?:\/\/|\/|#)/i.test(url || '') ? url : '#';
}

/** Items of one area → tree (top level + children by parent title), in list order. */
export function toNavLinks(items: INavigationItem[], area: NavigationArea): INavLink[] {
  const inArea: INavigationItem[] = items.filter((i: INavigationItem) => i.area === area);
  return inArea
    .filter((i: INavigationItem) => !i.parent)
    .map((top: INavigationItem): INavLink => {
      const children: INavLink[] = inArea
        .filter((c: INavigationItem) => c.parent === top.title)
        .map((c: INavigationItem): INavLink => ({ title: c.title, url: safeUrl(c.url) }));
      return { title: top.title, url: safeUrl(top.url), children: children.length ? children : undefined };
    });
}
