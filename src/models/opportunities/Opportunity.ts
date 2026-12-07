import { IListSchema, IMapContext, urlOf, lookupTitleOf, labelOf } from '../ListSchema';

/** List: Procurement Opportunities — web parts "NSPA Opportunities" and "Opportunity cards". */

export type OpportunityType = 'RFP' | 'FBO' | 'NPO';
export type OpportunityStatus = 'Active' | 'Pending' | 'Closed' | 'Overdue';

export const OPPORTUNITY_TYPES: OpportunityType[] = ['RFP', 'FBO', 'NPO'];
export const OPPORTUNITY_STATUSES: OpportunityStatus[] = ['Active', 'Pending', 'Closed', 'Overdue'];

export interface IOpportunity {
  id: number;
  /** Notice reference, e.g. "RFP-026". */
  reference: string;
  title: string;
  type: OpportunityType;
  owner: string;
  /** ISO date. */
  closingDate: string;
  status: OpportunityStatus;
  category?: string;
  /** Editorial audience hint. Metadata only — never a permission boundary. */
  audience?: string;
  url?: string;
  documentUrl?: string;
}

/** Internal names of the list columns. */
export const OPPORTUNITY_FIELDS: {
  reference: string; type: string; owner: string; closingDate: string; status: string;
  category: string; audience: string; url: string; documentUrl: string;
} = {
  reference: 'NspaReference',
  type: 'NspaType',
  owner: 'NspaOwner',
  closingDate: 'NspaClosingDate',
  status: 'NspaStatus',
  category: 'NspaCategory',
  audience: 'NspaAudience',
  url: 'NspaNoticeUrl',
  documentUrl: 'NspaDocumentUrl'
};

const F: typeof OPPORTUNITY_FIELDS = OPPORTUNITY_FIELDS;

export const OPPORTUNITIES_LIST: IListSchema<IOpportunity> = {
  key: 'opportunities',
  title: 'Procurement Opportunities',
  url: 'Lists/ProcurementOpportunities',
  baseTemplate: 100,
  fields: [
    { name: F.reference, displayName: 'Reference', type: 'Text', required: true, description: 'e.g. RFP-026' },
    { name: F.type, displayName: 'Type', type: 'Choice', required: true, indexed: true, choices: OPPORTUNITY_TYPES },
    { name: F.owner, displayName: 'Owner', type: 'User' },
    { name: F.closingDate, displayName: 'Closing date', type: 'DateTime', required: true, indexed: true,
      description: 'First clause of every query (lists above 5,000 items)' },
    { name: F.status, displayName: 'Status', type: 'Choice', required: true, indexed: true, choices: OPPORTUNITY_STATUSES },
    { name: F.category, displayName: 'Category', type: 'Text' },
    { name: F.audience, displayName: 'Audience label', type: 'Text', description: 'Editorial label, not a permission' },
    { name: F.url, displayName: 'Notice', type: 'URL' },
    { name: F.documentUrl, displayName: 'Related document', type: 'URL' }
  ],
  requiredFields: [F.closingDate, F.type, F.status],
  select: ['Id', 'Title', F.reference, F.type, `${F.owner}/Title`, F.closingDate, F.status, F.category, F.audience, F.url, F.documentUrl],
  expand: [F.owner],
  orderBy: `${F.closingDate} asc`,
  fromItem: (row: any, context: IMapContext): IOpportunity => ({
    id: row.Id,
    reference: row[F.reference] || `#${row.Id}`,
    title: row.Title,
    type: row[F.type],
    owner: lookupTitleOf(row[F.owner]),
    closingDate: row[F.closingDate],
    status: row[F.status],
    category: labelOf(row[F.category]),
    audience: row[F.audience],
    url: urlOf(row[F.url]),
    documentUrl: urlOf(row[F.documentUrl])
  })
};
