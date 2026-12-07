/** .ics (iCalendar) download built in the browser — used in mock mode, where there is no owssvr.dll. */

function pad(n: number): string { return n < 10 ? `0${n}` : `${n}`; }

/** "20260519T093000" (floating local time, as shown on the page). */
function icsDate(d: Date): string {
  return `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}T${pad(d.getHours())}${pad(d.getMinutes())}00`;
}

function icsText(value: string): string {
  return (value || '').replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n');
}

export interface IIcsEvent {
  id: number;
  title: string;
  start: Date;
  end?: Date;
  location?: string;
  description?: string;
}

/** Saves an .ics file (msSaveOrOpenBlob for IE11 / legacy Edge). */
export function downloadIcs(e: IIcsEvent): void {
  const end: Date = e.end || new Date(e.start.getTime() + 3600000);
  const ics: string = [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//NSPA//Intranet//EN', 'BEGIN:VEVENT',
    `UID:nspa-event-${e.id}@intranet`, `DTSTAMP:${icsDate(new Date())}`,
    `DTSTART:${icsDate(e.start)}`, `DTEND:${icsDate(end)}`,
    `SUMMARY:${icsText(e.title)}`, `LOCATION:${icsText(e.location)}`, `DESCRIPTION:${icsText(e.description)}`,
    'END:VEVENT', 'END:VCALENDAR'
  ].join('\r\n');
  const blob: Blob = new Blob([ics], { type: 'text/calendar;charset=utf-8' });
  const fileName: string = `${e.title.replace(/[^\w\- ]+/g, '').trim() || 'event'}.ics`;
  const nav: any = window.navigator;
  if (nav.msSaveOrOpenBlob) { nav.msSaveOrOpenBlob(blob, fileName); return; }
  const url: string = URL.createObjectURL(blob);
  const a: HTMLAnchorElement = document.createElement('a');
  a.href = url;
  a.setAttribute('download', fileName);
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}
