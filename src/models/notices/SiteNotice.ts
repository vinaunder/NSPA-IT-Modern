import { IListSchema, urlOf, urlDescriptionOf } from '../ListSchema';

/**
 * List: NSPA Site Notices — site-wide notices (e.g. planned maintenance) shown by the NSPA Global Chrome at
 * the top of every modern page, while "Show from" ≤ now ≤ "Show until". Lives in the same site as the
 * Global Navigation list (root of the site collection by default). Title holds the message.
 */

export type NoticeType = 'Critical' | 'Warning' | 'Maintenance' | 'Information';

export const NOTICE_TYPES: NoticeType[] = ['Critical', 'Warning', 'Maintenance', 'Information'];

export interface ISiteNotice {
  id: number;
  message: string;
  type: NoticeType;
  /** ISO date-time; empty = from now on. */
  showFrom?: string;
  /** ISO date-time; empty = until removed. */
  showUntil?: string;
  linkUrl?: string;
  /** Link text (description of the URL column). */
  linkText?: string;
  /** Users may close it (Critical notices never can). */
  dismissible: boolean;
  /** ISO date-time of the last edit: an edited notice shows again to users who closed it. */
  modified: string;
}

export const NOTICE_FIELDS: { type: string; showFrom: string; showUntil: string; link: string; dismissible: string } = {
  type: 'NspaNoticeType',
  showFrom: 'NspaShowFrom',
  showUntil: 'NspaShowUntil',
  link: 'NspaLink',
  dismissible: 'NspaDismissible'
};

const F: typeof NOTICE_FIELDS = NOTICE_FIELDS;

function noticeType(value: any): NoticeType {
  const text: string = String(value || '');
  return NOTICE_TYPES.indexOf(text as NoticeType) >= 0 ? text as NoticeType : 'Information';
}

export const SITE_NOTICES_LIST: IListSchema<ISiteNotice> = {
  key: 'siteNotices',
  title: 'NSPA Site Notices',
  url: 'Lists/NspaSiteNotices',
  baseTemplate: 100,
  fields: [
    { name: F.type, displayName: 'Type', type: 'Choice', required: true, choices: NOTICE_TYPES },
    { name: F.showFrom, displayName: 'Show from', type: 'DateTime', includeTime: true, description: 'Empty: at once' },
    { name: F.showUntil, displayName: 'Show until', type: 'DateTime', includeTime: true, description: 'Empty: until the item is deleted' },
    { name: F.link, displayName: 'More information', type: 'URL', description: 'Optional. The description is the link text' },
    { name: F.dismissible, displayName: 'Users can close it', type: 'Boolean' }
  ],
  requiredFields: [F.type],
  select: ['Id', 'Title', 'Modified', F.type, F.showFrom, F.showUntil, F.link, F.dismissible],
  orderBy: 'Modified desc',
  fromItem: (row: any): ISiteNotice => ({
    id: row.Id,
    message: row.Title || '',
    type: noticeType(row[F.type]),
    showFrom: row[F.showFrom] || undefined,
    showUntil: row[F.showUntil] || undefined,
    linkUrl: urlOf(row[F.link]),
    linkText: urlDescriptionOf(row[F.link]),
    dismissible: row[F.dismissible] === true || row[F.dismissible] === 1,
    modified: row.Modified || ''
  })
};
