import { IListSchema, urlOf, urlDescriptionOf } from '../ListSchema';

/**
 * Web part "NSPA Welcome tour" (home page): a step-by-step introduction to the intranet, opened once
 * per user. Steps come from the NSPA Tour Steps list; who has seen which tour version is kept in the
 * NSPA Tour Completions list (one item per user and version, Title = tour key).
 */

export interface ITourStep {
  id: number;
  title: string;
  /** Plain text, line breaks kept. */
  body: string;
  imageUrl?: string;
  /** Description of the Picture column. Empty = decorative. */
  imageAlt?: string;
}

export const TOUR_STEP_FIELDS: { body: string; image: string; sortOrder: string } = {
  body: 'NspaBody',
  image: 'NspaImage',
  sortOrder: 'NspaSortOrder'
};

const F: typeof TOUR_STEP_FIELDS = TOUR_STEP_FIELDS;

export const TOUR_STEPS_LIST: IListSchema<ITourStep> = {
  key: 'tourSteps',
  title: 'NSPA Tour Steps',
  url: 'Lists/NspaTourSteps',
  baseTemplate: 100,
  fields: [
    { name: F.body, displayName: 'Text', type: 'Note', required: true, description: 'Plain text (multiple lines)' },
    { name: F.image, displayName: 'Image', type: 'URL', picture: true, description: 'Optional. The description is the alt text' },
    { name: F.sortOrder, displayName: 'Order', type: 'Number' }
  ],
  requiredFields: [F.body],
  select: ['Id', 'Title', F.body, F.image],
  orderBy: `${F.sortOrder} asc`,
  fromItem: (row: any): ITourStep => ({
    id: row.Id,
    title: row.Title || '',
    body: row[F.body] || '',
    imageUrl: urlOf(row[F.image]),
    imageAlt: urlDescriptionOf(row[F.image])
  })
};

/**
 * One item per user and tour version, created by the user when they finish or skip the tour
 * (Title = tour key, Author = the user). Item-level permissions: users read and edit their own items only;
 * every user needs Contribute on this list (the web part sets both when it creates the list).
 */
export const TOUR_COMPLETIONS_LIST: IListSchema<{ id: number; key: string }> = {
  key: 'tourCompletions',
  title: 'NSPA Tour Completions',
  url: 'Lists/NspaTourCompletions',
  baseTemplate: 100,
  fields: [],
  requiredFields: [],
  select: ['Id', 'Title'],
  fromItem: (row: any): { id: number; key: string } => ({ id: row.Id, key: row.Title || '' })
};
