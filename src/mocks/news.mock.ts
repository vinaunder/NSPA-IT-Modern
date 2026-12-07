import { INewsItem } from '../models/news/NewsItem';

const NEWS_0: string = require('./assets/news-0.jpg');
const NEWS_1: string = require('./assets/news-1.jpg');
const NEWS_2: string = require('./assets/news-2.jpg');

/**
 * Illustrative items from the Figma file: News card 9:481 (with images) and
 * NSPA / Announcements List 36:167 (summary, pinned). The last one has expired (Archived tab).
 */
export function newsMock(): INewsItem[] {
  return [
    { id: 1, title: 'Inside the Agency’s support mission', category: 'Agency news', audience: 'All staff',
      published: '2026-05-18', source: 'Corporate Communications', imageUrl: NEWS_0, url: '#',
      summary: 'How teams across the Agency keep multinational operations supplied and supported.' },
    { id: 2, title: 'Supplier guidance and upcoming Industry Day', category: 'Procurement', audience: 'Suppliers',
      published: '2026-05-14', source: 'Procurement Office', imageUrl: NEWS_1, url: '#',
      summary: 'Registration for the Supplier Industry Day is open, with updated guidance for first-time suppliers.' },
    { id: 3, title: 'Programme update: working across borders', category: 'Programmes', audience: 'All staff',
      published: '2026-05-11', source: 'Programme Office', imageUrl: NEWS_2, url: '#',
      summary: 'A look at how programme teams coordinate delivery with partner nations.' },
    { id: 4, title: 'Portal maintenance on 25 June', category: 'Operational notice', audience: 'All staff',
      published: '2026-06-17', source: 'Digital Services', url: '#', pinned: true,
      summary: 'The intranet will be unavailable from 18:00 to 20:00 CEST. Save your work before the maintenance window begins.' },
    { id: 5, title: 'Updated supplier onboarding guidance', category: 'Procurement', audience: 'Suppliers',
      published: '2026-06-15', source: 'Procurement Office', url: '#',
      summary: 'The revised guide clarifies evidence requirements and includes the new supplier registration checklist.' },
    { id: 6, title: 'Quarterly operations briefing', category: 'Agency update', audience: 'All staff',
      published: '2026-06-11', source: 'Operations Directorate', url: '#',
      summary: 'The next briefing will cover service performance and priorities for the coming quarter.' },
    { id: 7, title: 'Office move: building B closed for one week', category: 'Operational notice', audience: 'All staff',
      published: '2026-04-02', expires: '2026-04-30', source: 'Facilities', url: '#',
      summary: 'Building B was closed while the new meeting rooms were fitted out.' }
  ];
}
