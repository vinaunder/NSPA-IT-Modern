import { IDiscussion, IDiscussionReply } from '../models/discussions/Discussion';

/** In mock mode "My topics" shows the topics of this author id. */
export const MOCK_CURRENT_USER_ID: number = 11;

function todayAt(time: string): string {
  const d: Date = new Date();
  const parts: string[] = time.split(':');
  d.setHours(parseInt(parts[0], 10), parseInt(parts[1], 10), 0, 0);
  return d.toISOString();
}

/** Illustrative topics from the Figma file (NSPA / Discussion List 36:161). */
export function discussionsMock(): IDiscussion[] {
  return [
    { id: 1, title: 'Q3 procurement milestones', excerpt: 'Milestones and owners for the third quarter.',
      author: 'Elena Martin', authorId: 11, created: '2026-06-02T08:00:00', lastUpdated: todayAt('09:15'),
      lastReplyBy: 'Sophie Laurent', replies: 8, isQuestion: false, isAnswered: false, bestAnswerId: 0, pinned: true, url: '#' },
    { id: 2, title: 'Where can I find the new supplier checklist?', excerpt: 'Is the checklist published yet?',
      author: 'Luca Meyer', authorId: 12, created: '2026-06-14T10:20:00', lastUpdated: '2026-06-16T11:05:00',
      lastReplyBy: 'Luca Meyer', replies: 4, isQuestion: true, isAnswered: true, bestAnswerId: 201, pinned: false, url: '#' },
    { id: 3, title: 'Feedback on the supplier briefing format', excerpt: 'What worked and what should change?',
      author: 'Sophie Laurent', authorId: 13, created: '2026-06-13T09:00:00', lastUpdated: '2026-06-15T16:40:00',
      lastReplyBy: 'Elena Martin', replies: 6, isQuestion: false, isAnswered: false, bestAnswerId: 0, pinned: false, url: '#' },
    { id: 4, title: 'Who can review the event registration form?', excerpt: 'Looking for a reviewer before Friday.',
      author: 'Amir Haddad', authorId: 14, created: '2026-06-12T14:30:00', lastUpdated: '2026-06-12T14:30:00',
      lastReplyBy: '', replies: 0, isQuestion: true, isAnswered: false, bestAnswerId: 0, pinned: false, url: '#' }
  ];
}

/** Illustrative replies, by discussion id (parentId). */
export function discussionRepliesMock(): IDiscussionReply[] {
  return [
    { id: 101, parentId: 1, author: 'Luca Meyer', created: '2026-06-03T09:12:00', body: 'Thanks Elena. Can we add the supplier briefing to the July milestones?' },
    { id: 102, parentId: 1, author: 'Elena Martin', created: '2026-06-03T10:40:00', body: 'Yes — added as milestone 4, owner Sophie.' },
    { id: 103, parentId: 1, author: 'Sophie Laurent', created: '2026-06-17T09:15:00', body: 'Confirmed. The draft agenda is in the Procurement library.' },
    { id: 201, parentId: 2, author: 'Sophie Laurent', created: '2026-06-14T11:02:00', body: 'It is in Supplier guidance, under Templates.' },
    { id: 202, parentId: 2, author: 'Luca Meyer', created: '2026-06-16T11:05:00', body: 'Found it, thank you!' },
    { id: 301, parentId: 3, author: 'Amir Haddad', created: '2026-06-13T15:30:00', body: 'Shorter slides and more time for questions would help.' },
    { id: 302, parentId: 3, author: 'Elena Martin', created: '2026-06-15T16:40:00', body: 'Agreed. Recording the session would help suppliers in other time zones.' }
  ];
}
