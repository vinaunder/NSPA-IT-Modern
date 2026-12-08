import { IListSchema, IMapContext, urlOf, urlDescriptionOf, lookupTitleOf } from '../ListSchema';

/**
 * List: Announcements — web parts "NSPA News & announcements" (Figma News card 9:481) and
 * "NSPA Announcements list" (Figma NSPA / Announcements List 36:167).
 * One item per article/announcement. The audience is an editorial label, NOT a permission:
 * whoever can read the list sees every item.
 */

export interface INewsItem {
  id: number;
  title: string;
  /** e.g. "Agency news" — first half of the eyebrow. */
  category: string;
  /** e.g. "All staff" — second half of the eyebrow. */
  audience: string;
  /** ISO date. */
  published: string;
  /** e.g. "Corporate Communications" */
  source: string;
  /** Short text under the title (Announcements list). */
  summary?: string;
  /** Shown first, with the "Pinned" badge (Announcements list). */
  pinned?: boolean;
  /** ISO date; after it the item moves to "Archived". */
  expires?: string;
  imageUrl?: string;
  imageAlt?: string;
  url?: string;
}

export const NEWS_FIELDS: {
  category: string; audience: string; publishDate: string; expires: string; source: string; image: string; link: string;
  summary: string; pinned: string;
} = {
  category: 'NspaCategory',
  audience: 'NspaAudience',
  publishDate: 'NspaPublishDate',
  expires: 'NspaExpires',
  source: 'NspaSource',
  image: 'NspaImage',
  link: 'NspaLink',
  summary: 'NspaSummary',
  pinned: 'NspaPinned'
};

const F: typeof NEWS_FIELDS = NEWS_FIELDS;

/** OData filter: already published and not expired, relative to `now`. */
export function newsVisibleFilter(now: Date): string {
  const iso: string = now.toISOString();
  return `${F.publishDate} le datetime'${iso}' and (${F.expires} eq null or ${F.expires} ge datetime'${iso}')`;
}

export const NEWS_LIST: IListSchema<INewsItem> = {
  key: 'news',
  title: 'Announcements',
  url: 'Lists/NspaAnnouncements',
  baseTemplate: 100,
  fields: [
    { name: F.publishDate, displayName: 'Publish date', type: 'DateTime', required: true, indexed: true },
    { name: F.expires, displayName: 'Expires', type: 'DateTime', description: 'Empty = never expires' },
    { name: F.category, displayName: 'Category', type: 'Text', description: 'e.g. Agency news' },
    { name: F.audience, displayName: 'Audience label', type: 'Text', description: 'Editorial label only, not a permission' },
    { name: F.source, displayName: 'Source', type: 'Text', description: 'e.g. Corporate Communications' },
    { name: F.image, displayName: 'Image', type: 'URL', picture: true, description: 'The description is the alternative text' },
    { name: F.link, displayName: 'Article link', type: 'URL' },
    { name: F.summary, displayName: 'Summary', type: 'Note', description: 'One or two sentences under the title' },
    { name: F.pinned, displayName: 'Pinned', type: 'Boolean', description: 'Keep at the top of the Announcements list' }
  ],
  requiredFields: [F.publishDate],
  select: ['Id', 'Title', F.category, F.audience, F.publishDate, F.expires, F.source, F.image, F.link, F.summary, F.pinned],
  orderBy: `${F.publishDate} desc`,
  fromItem: (row: any): INewsItem => ({
    id: row.Id,
    title: row.Title || '',
    category: row[F.category] || '',
    audience: row[F.audience] || '',
    published: row[F.publishDate],
    source: row[F.source] || '',
    imageUrl: urlOf(row[F.image]),
    imageAlt: urlDescriptionOf(row[F.image]),
    url: urlOf(row[F.link]),
    summary: row[F.summary] || '',
    pinned: !!row[F.pinned],
    expires: row[F.expires] || undefined
  })
};

/** Site Pages PromotedState: 2 = published news post (1 = news draft, 0 = ordinary page). */
const NEWS_POST: number = 2;

/** Pages without their own banner get this placeholder: shown as the card fallback instead. */
function bannerOf(value: any): string {
  const url: string = urlOf(value);
  return url && !/\/_layouts\/15\/images\/sitepagethumbnail\.png/i.test(url) ? url : undefined;
}

/**
 * Library: Site Pages (template 119) — web part "NSPA News & announcements" (Figma News card 9:481).
 * Only modern pages published as news posts (PromotedState = 2), newest first. Built-in columns only:
 * Title, Description (summary), BannerImageUrl (card image), FirstPublishedDate, Author (source).
 * Site Pages has no category / audience columns: the card eyebrow stays empty.
 */
export const NEWS_PAGES_LIST: IListSchema<INewsItem> = {
  key: 'newsPages',
  title: 'Site Pages',
  url: 'SitePages',
  baseTemplate: 119,
  fields: [],
  requiredFields: ['PromotedState', 'FirstPublishedDate', 'BannerImageUrl'],
  select: ['Id', 'Title', 'Description', 'BannerImageUrl', 'FirstPublishedDate', 'Created', 'FileRef', 'Author/Title'],
  expand: ['Author'],
  filter: `PromotedState eq ${NEWS_POST}`,
  orderBy: 'FirstPublishedDate desc',
  fromItem: (row: any, c: IMapContext): INewsItem => ({
    id: row.Id,
    title: row.Title || '',
    category: '',
    audience: '',
    published: row.FirstPublishedDate || row.Created,
    source: lookupTitleOf(row.Author),
    summary: row.Description || '',
    imageUrl: bannerOf(row.BannerImageUrl),
    imageAlt: undefined,
    url: row.FileRef ? `${c.origin}${row.FileRef}` : undefined
  })
};
