import { IListSchema } from '../ListSchema';

/** List: FAQ — web part "NSPA FAQ accordion". Title holds the question. */

export interface IFaqItem {
  question: string;
  answer: string;
}

export const FAQ_FIELDS: { answer: string; sortOrder: string } = {
  answer: 'NspaAnswer',
  sortOrder: 'NspaSortOrder'
};

const F: typeof FAQ_FIELDS = FAQ_FIELDS;

export const FAQ_LIST: IListSchema<IFaqItem> = {
  key: 'faq',
  title: 'FAQ',
  url: 'Lists/FAQ',
  baseTemplate: 100,
  fields: [
    { name: F.answer, displayName: 'Answer', type: 'Note', required: true, description: 'Plain text (multiple lines)' },
    { name: F.sortOrder, displayName: 'Order', type: 'Number' }
  ],
  requiredFields: [F.answer],
  select: ['Title', F.answer],
  orderBy: `${F.sortOrder} asc`,
  fromItem: (row: any): IFaqItem => ({
    question: row.Title,
    answer: row[F.answer] || ''
  })
};
