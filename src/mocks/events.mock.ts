import { IEventItem } from '../models/events/EventItem';

function pad(n: number): string { return n < 10 ? `0${n}` : `${n}`; }

/** Local ISO date-time in the current month (the calendar opens on today's month). */
function thisMonth(day: number, time: string): string {
  const now: Date = new Date();
  return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(day)}T${time}:00`;
}

/**
 * Illustrative events from the Figma file: Event card 9:501 (first two) and NSPA / Calendar 36:150
 * (moved to the current month so the calendar is never empty). Times are local to the browser.
 */
export function eventsMock(): IEventItem[] {
  return [
    { id: 1, title: 'Supplier Industry Day', start: '2026-05-19T09:30:00', end: '2026-05-19T16:00:00',
      location: 'Capellen / Online', allDay: false, category: 'Briefing' },
    { id: 2, title: 'Source File briefing', start: '2026-06-03T14:00:00', end: '2026-06-03T15:00:00',
      location: 'Online', allDay: false, category: 'Briefing' },
    { id: 3, title: 'Supplier briefing', start: thisMonth(2, '10:00'), end: thisMonth(2, '11:00'),
      location: 'Capellen', allDay: false, category: 'Briefing',
      description: 'Overview of open opportunities for registered suppliers, followed by questions from industry.' },
    { id: 4, title: 'RFP deadline', start: thisMonth(5, '00:00'), end: thisMonth(5, '23:59'),
      location: '', allDay: true, category: 'Deadline',
      description: 'Last day to submit bids through eBid. Late submissions are not accepted.' },
    { id: 5, title: 'Operations review', start: thisMonth(10, '14:00'), end: thisMonth(10, '15:30'),
      location: 'Online', allDay: false, category: 'Briefing' },
    { id: 6, title: 'Procurement clinic', start: thisMonth(17, '09:30'), end: thisMonth(17, '10:30'),
      location: 'Online', allDay: false, category: 'Briefing' },
    { id: 7, title: 'Q2 status update', start: thisMonth(17, '15:00'), end: thisMonth(17, '16:00'),
      location: 'Online', allDay: false, category: 'Agency update' },
    { id: 8, title: 'Bid review closes', start: thisMonth(19, '00:00'), end: thisMonth(19, '23:59'),
      location: '', allDay: true, category: 'Deadline',
      description: 'Last day to submit bids through eBid. Late submissions are not accepted.' },
    { id: 9, title: 'Logistics forum', start: thisMonth(23, '13:00'), end: thisMonth(23, '17:00'),
      location: 'Capellen', allDay: false, category: 'Briefing',
      description: 'Overview of open opportunities for registered suppliers, followed by questions from industry.' },
    { id: 10, title: 'Portal maintenance', start: thisMonth(25, '18:00'), end: thisMonth(25, '20:00'),
      location: '', allDay: false, category: 'Agency update',
      description: 'The intranet will be unavailable from 18:00 to 20:00 CEST. Save your work before the maintenance window begins.' },
    { id: 11, title: 'Quarterly report due', start: thisMonth(28, '00:00'), end: thisMonth(28, '23:59'),
      location: '', allDay: true, category: 'Deadline' }
  ];
}
