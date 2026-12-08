import { IListSchema, labelOf } from '../ListSchema';
import { htmlToText, textToHtml, isoDay } from '../../common/format';

/**
 * Calendar list (template 106) — web parts "NSPA Events" (Figma Event card 9:501) and
 * "NSPA Calendar" (Figma NSPA / Calendar 36:150).
 * Built-in columns (EventDate, EndDate, Location, fAllDayEvent) + NspaEventCategory, which
 * colours the calendar (the built-in Category column has other, fixed choices).
 * Recurring series are shown by their first occurrence only.
 */

/** Calendar legend, in the Figma order. Other values use the neutral colour. */
export const EVENT_CATEGORIES: string[] = ['Briefing', 'Deadline', 'Agency update'];

export interface IEventItem {
  id: number;
  title: string;
  /** ISO date-time. */
  start: string;
  end?: string;
  location: string;
  allDay: boolean;
  /** Plain text of the built-in Description column (rich text in SharePoint). */
  description?: string;
  /** One of EVENT_CATEGORIES (or empty). */
  category: string;
  /** Link to the item / .ics download; '#' in mock mode. */
  calendarUrl?: string;
}

/** OData filter: events overlapping [start, end) — e.g. the weeks shown by the calendar. */
export function eventsInRangeFilter(start: Date, end: Date): string {
  return `EventDate lt datetime'${end.toISOString()}' and EndDate ge datetime'${start.toISOString()}'`;
}

/** OData filter: events that have not ended yet. */
export function upcomingEventsFilter(now: Date): string {
  return `EndDate ge datetime'${now.toISOString()}'`;
}

export const EVENTS_LIST: IListSchema<IEventItem> = {
  key: 'events',
  title: 'Events',
  url: 'Lists/NspaEvents',
  baseTemplate: 106,
  fields: [
    { name: 'NspaEventCategory', displayName: 'Event category', type: 'Choice', choices: EVENT_CATEGORIES,
      description: 'Colour in the NSPA Calendar' }
  ],
  requiredFields: ['EventDate', 'EndDate'],
  select: ['Id', 'Title', 'EventDate', 'EndDate', 'Location', 'fAllDayEvent', 'Description', 'NspaEventCategory'],
  orderBy: 'EventDate asc',
  fromItem: (row: any): IEventItem => ({
    id: row.Id,
    title: row.Title || '',
    start: row.EventDate,
    end: row.EndDate,
    location: row.Location || '',
    allDay: !!row.fAllDayEvent,
    description: htmlToText(row.Description),
    category: labelOf(row.NspaEventCategory)
  })
};

/** What the "New event" form collects. */
export interface IEventDraft {
  title: string;
  category: string;
  allDay: boolean;
  /** Local date-times (all-day: only the dates count). */
  start: Date;
  end: Date;
  location: string;
  description: string;
}

/**
 * Draft → REST body of the calendar item. All-day events are stored by SharePoint as
 * 00:00–23:59 "UTC" of the calendar days (no time zone conversion), like the list form does.
 */
export function toEventItemBody(d: IEventDraft): { [field: string]: any } {
  return {
    Title: d.title,
    EventDate: d.allDay ? `${isoDay(d.start)}T00:00:00Z` : d.start.toISOString(),
    EndDate: d.allDay ? `${isoDay(d.end)}T23:59:00Z` : d.end.toISOString(),
    fAllDayEvent: d.allDay,
    Location: d.location,
    Description: textToHtml(d.description),
    NspaEventCategory: d.category || null
  };
}

/** Draft → model, for mock mode (shown on the page, not saved). */
export function eventFromDraft(d: IEventDraft, id: number): IEventItem {
  return {
    id,
    title: d.title,
    start: d.allDay ? `${isoDay(d.start)}T00:00:00` : d.start.toISOString(),
    end: d.allDay ? `${isoDay(d.end)}T23:59:00` : d.end.toISOString(),
    location: d.location,
    allDay: d.allDay,
    description: d.description,
    category: d.category
  };
}
