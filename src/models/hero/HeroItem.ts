import { IListSchema, urlOf, urlDescriptionOf } from '../ListSchema';

/**
 * List: Hero — web part "NSPA Hero" (Figma 9:384).
 * The first item (by order) is the main feature; the next two are the supporting tiles.
 */

export interface IHeroItem {
  title: string;
  /** e.g. "Featured / Agency overview" or "Programmes". */
  eyebrow: string;
  /** Main feature only. */
  description: string;
  /** Main feature only, e.g. "Discover our mission". */
  linkText: string;
  url?: string;
  imageUrl: string;
  imageAlt?: string;
}

export const HERO_FIELDS: { eyebrow: string; description: string; linkText: string; link: string; image: string; sortOrder: string } = {
  eyebrow: 'NspaEyebrow',
  description: 'NspaDescription',
  linkText: 'NspaLinkText',
  link: 'NspaLink',
  image: 'NspaImage',
  sortOrder: 'NspaSortOrder'
};

const F: typeof HERO_FIELDS = HERO_FIELDS;

export const HERO_LIST: IListSchema<IHeroItem> = {
  key: 'hero',
  title: 'Hero',
  url: 'Lists/NspaHero',
  baseTemplate: 100,
  fields: [
    { name: F.image, displayName: 'Image', type: 'URL', picture: true, required: true, description: 'The description is the alternative text' },
    { name: F.eyebrow, displayName: 'Label', type: 'Text', description: 'e.g. Featured / Agency overview' },
    { name: F.description, displayName: 'Description', type: 'Note', description: 'Main feature (first item) only' },
    { name: F.linkText, displayName: 'Link text', type: 'Text', description: 'Main feature only, e.g. Discover our mission' },
    { name: F.link, displayName: 'Link', type: 'URL' },
    { name: F.sortOrder, displayName: 'Order', type: 'Number', description: '1 = main feature, 2 and 3 = tiles' }
  ],
  requiredFields: [F.image],
  select: ['Title', F.eyebrow, F.description, F.linkText, F.link, F.image],
  orderBy: `${F.sortOrder} asc`,
  fromItem: (row: any): IHeroItem => ({
    title: row.Title || '',
    eyebrow: row[F.eyebrow] || '',
    description: row[F.description] || '',
    linkText: row[F.linkText] || '',
    url: urlOf(row[F.link]),
    imageUrl: urlOf(row[F.image]),
    imageAlt: urlDescriptionOf(row[F.image])
  })
};
