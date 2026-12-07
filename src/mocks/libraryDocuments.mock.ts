import { ILibraryDocument } from '../models/libraryDocuments/LibraryDocument';

/** Illustrative files from the Figma file (Document Library 9:542). */
export function libraryDocumentsMock(): ILibraryDocument[] {
  return [
    { id: 1, name: 'Supplier onboarding guide.pdf', url: '#', fileType: 'pdf', version: '3.2', checkedOutBy: '',
      classification: 'Supplier guidance', modified: '2026-05-18' },
    { id: 2, name: 'Procurement policy.docx', url: '#', fileType: 'docx', version: '2.1', checkedOutBy: 'Luca Weber',
      classification: 'Internal policy', modified: '2026-05-12' }
  ];
}
