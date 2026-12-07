import { IListSchema, lookupTitleOf } from '../ListSchema';

/** List: Supplier Requests — web part "NSPA Supplier request form" (writes new items). */

export interface ISupplierRequest {
  title: string;
  /** Term label or category chosen in the form. */
  category: string;
  /** Site user ID of the reviewer (people picker). */
  reviewerId?: number;
  /** Read-only: reviewer name when the item is read back. */
  reviewerName?: string;
}

export const SUPPLIER_REQUEST_FIELDS: { category: string; reviewer: string } = {
  category: 'NspaCategory',
  reviewer: 'NspaReviewer'
};

const F: typeof SUPPLIER_REQUEST_FIELDS = SUPPLIER_REQUEST_FIELDS;

export const SUPPLIER_REQUESTS_LIST: IListSchema<ISupplierRequest> = {
  key: 'supplierRequests',
  title: 'Supplier Requests',
  url: 'Lists/SupplierRequests',
  baseTemplate: 100,
  fields: [
    { name: F.category, displayName: 'Taxonomy', type: 'Text', required: true, description: 'Receives the term or category label' },
    { name: F.reviewer, displayName: 'Assigned reviewer', type: 'User' }
  ],
  requiredFields: [F.category, F.reviewer],
  select: ['Title', F.category, `${F.reviewer}/Title`, `${F.reviewer}Id`],
  expand: [F.reviewer],
  orderBy: 'Created desc',
  fromItem: (row: any): ISupplierRequest => ({
    title: row.Title,
    category: row[F.category] || '',
    reviewerId: row[`${F.reviewer}Id`],
    reviewerName: lookupTitleOf(row[F.reviewer])
  })
};

/** Model → REST body for a new item. Person columns are written as <Name>Id. */
export function toSupplierRequestItem(request: ISupplierRequest): { [field: string]: any } {
  const body: { [field: string]: any } = { Title: request.title, [F.category]: request.category };
  if (request.reviewerId) { body[`${F.reviewer}Id`] = request.reviewerId; }
  return body;
}
