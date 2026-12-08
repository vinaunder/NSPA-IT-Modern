import { IListSchema, IMapContext, lookupTitleOf, numberOf } from '../ListSchema';
import { htmlToText } from '../../common/format';

export { htmlToText };

/**
 * Discussion Board (template 108) — web part "NSPA Discussion list" (Figma NSPA / Discussion List 36:161).
 * Built-in columns + NspaPinned. Each discussion is a folder (FSObjType = 1); its replies are items
 * inside it whose ParentItemID points to the discussion (or to the reply they answer).
 */

export type DiscussionStatus = 'Pinned' | 'Answered' | 'Open' | 'Unanswered';

export interface IDiscussion {
  id: number;
  title: string;
  /** Plain text of the first post. */
  excerpt: string;
  author: string;
  /** User id of the author ("My topics"). */
  authorId: number;
  /** ISO date. */
  created: string;
  /** ISO date of the last post. */
  lastUpdated: string;
  /** Author of the last reply (empty = no replies yet). */
  lastReplyBy: string;
  replies: number;
  isQuestion: boolean;
  isAnswered: boolean;
  /** Id of the reply marked as best answer (0 = none). */
  bestAnswerId: number;
  pinned: boolean;
  /** Thread page (Flat.aspx); '#' in mock mode. */
  url: string;
}

export interface IDiscussionReply {
  id: number;
  /** The discussion (or reply) it answers. */
  parentId: number;
  author: string;
  /** ISO date. */
  created: string;
  /** Plain text. */
  body: string;
}

/** What the "New discussion" form collects. */
export interface IDiscussionDraft {
  title: string;
  body: string;
  isQuestion: boolean;
}

/** The single badge of the Status column, in this order of precedence. */
export function discussionStatus(d: IDiscussion): DiscussionStatus {
  if (d.pinned) { return 'Pinned'; }
  if (d.isAnswered) { return 'Answered'; }
  return d.replies > 0 ? 'Open' : 'Unanswered';
}

/** Draft → model, for mock mode (shown on the page, not saved). */
export function discussionFromDraft(d: IDiscussionDraft, id: number, author: string, authorId: number): IDiscussion {
  const now: string = new Date().toISOString();
  return {
    id, title: d.title, excerpt: d.body, author, authorId, created: now, lastUpdated: now, lastReplyBy: '',
    replies: 0, isQuestion: d.isQuestion, isAnswered: false, bestAnswerId: 0, pinned: false, url: '#'
  };
}

export const DISCUSSIONS_LIST: IListSchema<IDiscussion> = {
  key: 'discussions',
  title: 'Discussions',
  url: 'Lists/NspaDiscussions',
  baseTemplate: 108,
  fields: [
    { name: 'NspaPinned', displayName: 'Pinned', type: 'Boolean', description: 'Keep at the top with the "Pinned" badge' }
  ],
  requiredFields: ['DiscussionLastUpdated'],
  select: ['Id', 'Title', 'Body', 'FileRef', 'Created', 'DiscussionLastUpdated', 'Folder/ItemCount', 'IsQuestion', 'BestAnswerId',
    'AuthorId', 'Author/Title', 'LastReplyBy/Title', 'NspaPinned'],
  // Replies = files inside the discussion folder (ItemChildCount is not exposed by REST on 2019 / SE)
  expand: ['Author', 'LastReplyBy', 'Folder'],
  // Discussions are the folders at the root of the board; FSObjType is indexed by SharePoint
  filter: 'FSObjType eq 1',
  orderBy: 'DiscussionLastUpdated desc',
  fromItem: (row: any, c: IMapContext): IDiscussion => {
    const folder: string = row.FileRef || '';
    const listUrl: string = folder.substring(0, folder.lastIndexOf('/'));
    return {
      id: row.Id,
      title: row.Title || '',
      excerpt: htmlToText(row.Body),
      author: lookupTitleOf(row.Author),
      authorId: numberOf(row.AuthorId, -1),
      created: row.Created,
      lastUpdated: row.DiscussionLastUpdated || row.Created,
      lastReplyBy: lookupTitleOf(row.LastReplyBy),
      replies: numberOf(row.Folder && row.Folder.ItemCount),
      isQuestion: !!row.IsQuestion,
      isAnswered: !!row.BestAnswerId,
      bestAnswerId: numberOf(row.BestAnswerId),
      pinned: !!row.NspaPinned,
      url: `${c.origin}${listUrl}/Flat.aspx?RootFolder=${encodeURIComponent(folder)}`
    };
  }
};

/**
 * Replies of the same board (messages: FSObjType = 0), read for the side panel with
 * an extra filter "ParentItemID eq <id>" on the top-level replies, ordered by date.
 */
export const DISCUSSION_REPLIES_LIST: IListSchema<IDiscussionReply> = {
  key: 'discussionReplies',
  title: 'Discussions',
  url: 'Lists/NspaDiscussions',
  baseTemplate: 108,
  fields: [],
  requiredFields: [],
  select: ['Id', 'Body', 'Created', 'ParentItemID', 'Author/Title'],
  expand: ['Author'],
  filter: 'FSObjType eq 0',
  orderBy: 'Created asc',
  fromItem: (row: any): IDiscussionReply => ({
    id: row.Id,
    parentId: numberOf(row.ParentItemID),
    author: lookupTitleOf(row.Author),
    created: row.Created,
    body: htmlToText(row.Body)
  })
};

/** OData filter: replies to the discussion. */
export function repliesFilter(discussionId: number): string {
  return `ParentItemID eq ${discussionId}`;
}
