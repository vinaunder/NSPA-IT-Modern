import { IIssue } from '../models/issues/Issue';

/** Illustrative issues from the Figma file (Issues log 9:846). */
export function issuesMock(): IIssue[] {
  return [
    { id: 43, reference: 'ISS-043', title: 'Supplier profile needs review', owner: 'Daniel Morgan', updated: '2026-05-18', status: 'Pending' },
    { id: 48, reference: 'ISS-048', title: 'Missing document metadata', owner: 'Luca Weber', updated: '2026-05-17', status: 'Active' },
    { id: 52, reference: 'ISS-052', title: 'Update the Industry Day page', owner: 'Amélie Laurent', updated: '2026-05-14', status: 'Closed' }
  ];
}
