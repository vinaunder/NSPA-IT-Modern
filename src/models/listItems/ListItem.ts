import { IListSchema, lookupTitleOf } from '../ListSchema';

/**
 * Any custom list — web part "NSPA List" (grid, Figma 9:1032). Only built-in columns: the editor
 * picks the list's own columns in the property pane. "Create list" in the setup panel creates an
 * empty custom list named "NSPA List".
 */

export interface IListItem {
  id: number;
  title: string;
  author: string;
  /** ISO date. */
  modified: string;
}

export const LIST_ITEMS: IListSchema<IListItem> = {
  key: 'listItems',
  title: 'NSPA List',
  url: 'Lists/NspaList',
  baseTemplate: 100,
  fields: [],
  requiredFields: [],
  select: ['Id', 'Title', 'Modified', 'Author/Title'],
  expand: ['Author'],
  orderBy: 'Modified desc',
  fromItem: (row: any): IListItem => ({
    id: row.Id,
    title: row.Title || '',
    author: lookupTitleOf(row.Author),
    modified: row.Modified
  })
};
