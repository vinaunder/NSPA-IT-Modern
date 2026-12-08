import { IListItem } from '../models/listItems/ListItem';

/** Illustrative items for the generic list grid (sample data, not real records). */
export function listItemsMock(): IListItem[] {
  return [
    { id: 1, title: 'Supplier onboarding checklist review', author: 'Luca Weber', modified: '2026-05-20' },
    { id: 2, title: 'Quarterly procurement report', author: 'Anna Schmidt', modified: '2026-05-18' },
    { id: 3, title: 'Industry Day registration follow-up', author: 'Marc Dupont', modified: '2026-05-15' },
    { id: 4, title: 'Framework contract renewal', author: 'Sofia Rossi', modified: '2026-05-11' },
    { id: 5, title: 'Integrity training reminder', author: 'Jan de Vries', modified: '2026-05-07' }
  ];
}
