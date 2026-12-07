import { IListSchema, IMapContext, lookupTitleOf, numberOf } from '../ListSchema';

/** Any document library — web part "NSPA Featured documents". Uses built-in columns only. */

export interface IDocument {
  id: number;
  title: string;
  url: string;
  /** File extension, e.g. "pdf". */
  fileType: string;
  sizeBytes: number;
  /** ISO date. */
  modified: string;
  /** Name shown in the activity line, e.g. "Procurement Office". */
  author: string;
  authorPhoto?: string;
  previewUrl?: string;
}

export const DOCUMENTS_LIBRARY: IListSchema<IDocument> = {
  key: 'documents',
  title: 'Documents',
  url: 'Shared Documents',
  baseTemplate: 101,
  fields: [],
  requiredFields: [],
  select: ['Id', 'Title', 'FileLeafRef', 'FileRef', 'File_x0020_Type', 'File_x0020_Size', 'Modified', 'Editor/Title', 'Editor/EMail'],
  expand: ['Editor'],
  // Files only (no folders); FSObjType is indexed by SharePoint
  filter: 'FSObjType eq 0',
  orderBy: 'Modified desc',
  fromItem: (row: any, c: IMapContext): IDocument => {
    const absolute: string = `${c.origin}${row.FileRef}`;
    const email: string = row.Editor && row.Editor.EMail;
    return {
      id: row.Id,
      title: row.Title || (row.FileLeafRef || '').replace(/\.[^.]+$/, ''),
      url: absolute,
      fileType: row.File_x0020_Type || '',
      sizeBytes: numberOf(row.File_x0020_Size),
      modified: row.Modified,
      author: lookupTitleOf(row.Editor),
      // On-premises handlers (no Graph)
      authorPhoto: email ? `${c.webUrl}/_layouts/15/userphoto.aspx?size=S&accountname=${encodeURIComponent(email)}` : undefined,
      previewUrl: `${c.webUrl}/_layouts/15/getpreview.ashx?path=${encodeURIComponent(absolute)}`
    };
  }
};
