import { IDocument } from '../models/documents/Document';

const previewPublication: string = require('./assets/preview-publication.jpg');
const previewPolicy: string = require('./assets/preview-policy.jpg');
const authorPublication: string = require('./assets/author-publication.jpg');
const authorPolicy: string = require('./assets/author-policy.jpg');

/** Illustrative documents from the Figma file. */
export function documentsMock(): IDocument[] {
  return [
    { id: 1, title: 'Supplier onboarding guide', url: '#', fileType: 'pdf', sizeBytes: 2.4 * 1024 * 1024, modified: '2026-05-18',
      author: 'Procurement Office', authorPhoto: authorPublication, previewUrl: previewPublication },
    { id: 2, title: 'Integrity and gift policy', url: '#', fileType: 'pdf', sizeBytes: 460 * 1024, modified: '2026-05-12',
      author: 'Communications', authorPhoto: authorPolicy, previewUrl: previewPolicy }
  ];
}
