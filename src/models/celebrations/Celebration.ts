import { IListSchema } from '../ListSchema';

/** List: Celebrations — web part "NSPA Celebrations & recognition". */

export type CelebrationType = 'Birthday' | 'Anniversary' | 'Newcomer' | 'Award';

export const CELEBRATION_TYPES: CelebrationType[] = ['Birthday', 'Anniversary', 'Newcomer', 'Award'];

export interface ICelebration {
  type: CelebrationType;
  /** e.g. "May birthdays", "5 years with the Agency" */
  title: string;
  /** e.g. "Amélie Laurent · 19 May" */
  subtitle: string;
}

export const CELEBRATION_FIELDS: { type: string; subtitle: string; eventDate: string; published: string } = {
  type: 'NspaCelebrationType',
  subtitle: 'NspaSubtitle',
  eventDate: 'NspaEventDate',
  published: 'NspaPublished'
};

const F: typeof CELEBRATION_FIELDS = CELEBRATION_FIELDS;

export const CELEBRATIONS_LIST: IListSchema<ICelebration> = {
  key: 'celebrations',
  title: 'Celebrations',
  url: 'Lists/Celebrations',
  baseTemplate: 100,
  fields: [
    { name: F.type, displayName: 'Type', type: 'Choice', required: true, choices: CELEBRATION_TYPES, description: 'Selects the tab' },
    { name: F.subtitle, displayName: 'Subtitle', type: 'Text', description: 'e.g. Daniel Morgan · 20 May' },
    { name: F.eventDate, displayName: 'Date', type: 'DateTime', required: true, indexed: true, description: 'Sort order' },
    { name: F.published, displayName: 'Published (consent given)', type: 'Boolean', required: true, indexed: true,
      description: 'Only published entries are shown' }
  ],
  requiredFields: [F.type, F.published],
  select: ['Title', F.type, F.subtitle],
  // Personal milestones are only shown with the colleague's consent
  filter: `${F.published} eq 1`,
  orderBy: `${F.eventDate} desc`,
  fromItem: (row: any): ICelebration => ({
    type: row[F.type],
    title: row.Title,
    subtitle: row[F.subtitle] || ''
  })
};
