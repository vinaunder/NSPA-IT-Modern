import { IListSchema, lookupTitleOf } from '../ListSchema';
import { OpportunityStatus } from '../opportunities/Opportunity';

/** List: Issues Log — web part "NSPA Issues log" (Figma 9:846). Title holds the issue. */

export type IssuePriority = 'High' | 'Medium' | 'Low';

export interface IIssue {
  id: number;
  /** e.g. "ISS-043" (NspaReference, or built from the item ID). */
  reference: string;
  title: string;
  owner: string;
  /** ISO date. */
  updated: string;
  priority?: IssuePriority;
  /** Same values as the status badge: Active, Pending, Closed, Overdue. */
  status: OpportunityStatus;
  url?: string;
}

export const ISSUE_STATUSES: OpportunityStatus[] = ['Active', 'Pending', 'Closed', 'Overdue'];
export const ISSUE_PRIORITIES: IssuePriority[] = ['High', 'Medium', 'Low'];

export const ISSUE_FIELDS: { reference: string; owner: string; priority: string; status: string } = {
  reference: 'NspaReference',
  owner: 'NspaOwner',
  priority: 'NspaPriority',
  status: 'NspaStatus'
};

const F: typeof ISSUE_FIELDS = ISSUE_FIELDS;

/** 43 → "ISS-043" */
export function issueReference(id: number): string {
  const n: string = String(id);
  return `ISS-${n.length < 3 ? `00${n}`.slice(-3) : n}`;
}

export const ISSUES_LIST: IListSchema<IIssue> = {
  key: 'issues',
  title: 'Issues Log',
  url: 'Lists/IssuesLog',
  baseTemplate: 100,
  fields: [
    { name: F.reference, displayName: 'Reference', type: 'Text', description: 'Optional, e.g. ISS-043 (empty = built from the ID)' },
    { name: F.owner, displayName: 'Owner', type: 'User' },
    { name: F.priority, displayName: 'Priority', type: 'Choice', choices: ISSUE_PRIORITIES },
    { name: F.status, displayName: 'Status', type: 'Choice', required: true, indexed: true, choices: ISSUE_STATUSES }
  ],
  requiredFields: [F.status],
  select: ['Id', 'Title', 'Modified', F.reference, `${F.owner}/Title`, F.priority, F.status],
  expand: [F.owner],
  orderBy: 'Modified desc',
  fromItem: (row: any): IIssue => ({
    id: row.Id,
    reference: row[F.reference] || issueReference(row.Id),
    title: row.Title || '',
    owner: lookupTitleOf(row[F.owner]),
    updated: row.Modified,
    priority: row[F.priority] || undefined,
    status: row[F.status] || 'Active'
  })
};
