import { IListSchema, urlOf, urlDescriptionOf } from '../ListSchema';

/** List: Highlights — web part "NSPA Highlights carousel". One item per slide. */

export interface IHighlight {
  title: string;
  imageUrl?: string;
  /** Alt text: the description of the Picture column. Empty = decorative. */
  imageAlt?: string;
  linkUrl?: string;
}

export const HIGHLIGHT_FIELDS: { image: string; link: string; sortOrder: string } = {
  image: 'NspaImage',
  link: 'NspaLink',
  sortOrder: 'NspaSortOrder'
};

const F: typeof HIGHLIGHT_FIELDS = HIGHLIGHT_FIELDS;

export const HIGHLIGHTS_LIST: IListSchema<IHighlight> = {
  key: 'highlights',
  title: 'Highlights',
  url: 'Lists/Highlights',
  baseTemplate: 100,
  fields: [
    { name: F.image, displayName: 'Image', type: 'URL', picture: true, description: 'The description is the alt text' },
    { name: F.link, displayName: 'Link', type: 'URL' },
    { name: F.sortOrder, displayName: 'Order', type: 'Number' }
  ],
  requiredFields: [F.image],
  select: ['Title', F.image, F.link],
  orderBy: `${F.sortOrder} asc`,
  fromItem: (row: any): IHighlight => ({
    title: row.Title,
    imageUrl: urlOf(row[F.image]),
    imageAlt: urlDescriptionOf(row[F.image]),
    linkUrl: urlOf(row[F.link])
  })
};
