import { IListSchema, IMapContext, lookupTitleOf, labelOf } from '../ListSchema';

/**
 * Library: Controlled Documents — web part "NSPA Document library" (Figma 9:542).
 * Name, version and check-out state are built-in columns; Classification is ours.
 */

export interface ILibraryDocument {
  id: number;
  /** File name with extension, e.g. "Supplier onboarding guide.pdf". */
  name: string;
  url: string;
  fileType: string;
  /** e.g. "3.2" */
  version: string;
  /** Who has the file checked out; empty = checked in. */
  checkedOutBy: string;
  classification: string;
  /** ISO date. */
  modified: string;
}

export const LIBRARY_DOCUMENT_FIELDS: { classification: string } = {
  classification: 'NspaClassification'
};

const F: typeof LIBRARY_DOCUMENT_FIELDS = LIBRARY_DOCUMENT_FIELDS;

export const LIBRARY_DOCUMENTS: IListSchema<ILibraryDocument> = {
  key: 'libraryDocuments',
  title: 'Controlled Documents',
  url: 'ControlledDocuments',
  baseTemplate: 101,
  fields: [
    { name: F.classification, displayName: 'Classification', type: 'Text', required: true, indexed: true,
      description: 'e.g. Supplier guidance, Internal policy' }
  ],
  requiredFields: [F.classification],
  select: ['Id', 'FileLeafRef', 'FileRef', 'File_x0020_Type', 'OData__UIVersionString', 'Modified', 'CheckoutUser/Title', F.classification],
  expand: ['CheckoutUser'],
  // Files only; FSObjType is indexed by SharePoint
  filter: 'FSObjType eq 0',
  orderBy: 'Modified desc',
  fromItem: (row: any, c: IMapContext): ILibraryDocument => ({
    id: row.Id,
    name: row.FileLeafRef || '',
    url: `${c.origin}${row.FileRef}`,
    fileType: row.File_x0020_Type || '',
    version: row.OData__UIVersionString || '',
    checkedOutBy: lookupTitleOf(row.CheckoutUser),
    classification: labelOf(row[F.classification]),
    modified: row.Modified
  })
};
