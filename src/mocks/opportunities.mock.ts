import { IOpportunity } from '../models/opportunities/Opportunity';
import { addDays } from '../common/format';

/**
 * Illustrative records from the Figma file — not real procurement data.
 * `days` is relative to today so the "next 30 days" view always has content.
 */
const ROWS: Array<IOpportunity & { days: number }> = [
  { id: 1, reference: 'RFP-026', title: 'Facilities maintenance services', type: 'RFP', owner: 'Daniel Morgan',
    days: 7, closingDate: '', status: 'Active', category: 'Facilities', audience: 'Suppliers', url: '#' },
  { id: 2, reference: 'FBO-041', title: 'Supplier outreach for facilities', type: 'FBO', owner: 'Amélie Laurent',
    days: 11, closingDate: '', status: 'Pending', category: 'Facilities', audience: 'Suppliers', url: '#' },
  { id: 3, reference: 'NPO-014', title: 'Workplace support services', type: 'NPO', owner: 'Luca Weber',
    days: -3, closingDate: '', status: 'Closed', category: 'Operations', audience: 'All staff', url: '#' },
  { id: 4, reference: 'RFP-031', title: 'Fuel logistics framework', type: 'RFP', owner: 'Amélie Laurent',
    days: 21, closingDate: '', status: 'Active', category: 'Logistics', audience: 'Procurement', url: '#' },
  { id: 5, reference: 'FBO-044', title: 'Airlift ground handling', type: 'FBO', owner: 'Daniel Morgan',
    days: 25, closingDate: '', status: 'Active', category: 'Operations', audience: 'Suppliers', url: '#' },
  { id: 6, reference: 'RFP-019', title: 'Network security assessment', type: 'RFP', owner: 'Luca Weber',
    days: -10, closingDate: '', status: 'Overdue', category: 'ICT', audience: 'Procurement', url: '#' },
  { id: 7, reference: 'NPO-017', title: 'Medical supplies framework', type: 'NPO', owner: 'Amélie Laurent',
    days: 40, closingDate: '', status: 'Pending', category: 'Logistics', audience: 'Suppliers', url: '#' }
];

export function opportunitiesMock(): IOpportunity[] {
  const today: Date = new Date();
  return ROWS.map((r: IOpportunity & { days: number }): IOpportunity => ({
    id: r.id, reference: r.reference, title: r.title, type: r.type, owner: r.owner,
    closingDate: addDays(today, r.days).toISOString(),
    status: r.status, category: r.category, audience: r.audience, url: r.url
  }));
}
