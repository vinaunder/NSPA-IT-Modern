import { IListSchema, lookupTitleOf } from '../ListSchema';

/**
 * A custom, contacts or task list — web part "NSPA List" (grid, Figma 9:1032). Only built-in columns:
 * the editor picks the list's own columns in the property pane. "Create list" in the setup panel
 * creates an empty custom list named "NSPA List".
 */

/** List templates the NSPA List picker offers. */
export const LIST_TEMPLATES: { [name: string]: number } = {
  customList: 100,
  contacts: 105,
  tasks: 107,
  datasheet: 120,
  /** "Tasks" app of SharePoint 2013 and later (timeline, subtasks). */
  tasksWithTimeline: 171
};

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
  baseTemplate: LIST_TEMPLATES.customList,
  pickerTemplates: [LIST_TEMPLATES.customList, LIST_TEMPLATES.datasheet, LIST_TEMPLATES.contacts,
    LIST_TEMPLATES.tasks, LIST_TEMPLATES.tasksWithTimeline],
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
