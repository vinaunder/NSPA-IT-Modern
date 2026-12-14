const MONTHS: string[] = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/** "29 May 2026" — the date format used across the NSPA design. */
export function formatDate(value: string | Date): string {
  if (!value) { return ''; }
  const d: Date = typeof value === 'string' ? new Date(value) : value;
  if (isNaN(d.getTime())) { return ''; }
  const day: string = d.getDate() < 10 ? `0${d.getDate()}` : `${d.getDate()}`;
  return `${day} ${MONTHS[d.getMonth()]} ${d.getFullYear()}`;
}

/** "5,240" */
export function formatNumber(value: number): string {
  return String(value).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

export function addDays(date: Date, days: number): Date {
  const d: Date = new Date(date.getTime());
  d.setDate(d.getDate() + days);
  return d;
}

/** Joins class names, skipping falsy values (React 15 has no helper). */
export function css(...names: Array<string | false | undefined | null>): string {
  return names.filter((n: string) => !!n).join(' ');
}

function pad2(n: number): string { return n < 10 ? `0${n}` : `${n}`; }

/** "Today, 09:15" for today, otherwise formatDate ("16 Jun 2026"). Figma: Discussion List "Last activity". */
export function formatActivity(value: string, todayLabel: string): string {
  if (!value) { return ''; }
  const d: Date = new Date(value);
  if (isNaN(d.getTime())) { return ''; }
  const now: Date = new Date();
  if (d.getFullYear() === now.getFullYear() && d.getMonth() === now.getMonth() && d.getDate() === now.getDate()) {
    return `${todayLabel}, ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
  }
  return formatDate(d);
}

/** Replaces {0}, {1}… in a localized string. */
export function format(template: string, ...values: Array<string | number>): string {
  return template.replace(/\{(\d+)\}/g, (m: string, i: string) => values[+i] !== undefined ? String(values[+i]) : m);
}

/**
 * HTML (rich text column) → plain text. Parsed in an inert document (no scripts, no image loads),
 * so list content is never injected into the page as HTML. Paragraphs and line breaks become new lines.
 */
export function htmlToText(html: string): string {
  if (!html) { return ''; }
  const marked: string = html.replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li|h[1-6])>/gi, '\n');
  let text: string;
  try {
    const doc: Document = document.implementation.createHTMLDocument('');
    doc.body.innerHTML = marked;
    text = doc.body.textContent || '';
  } catch (e) {
    text = marked.replace(/<[^>]*>/g, ' ');
  }
  return text.replace(/\u200b/g, '').replace(/[ \t\r\f\v\u00a0]+/g, ' ').replace(/ *\n */g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

/** Plain text → minimal HTML for a rich text column (escaped; new lines become <br>). */
export function textToHtml(text: string): string {
  const escaped: string = (text || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  return `<div>${escaped.replace(/\r?\n/g, '<br>')}</div>`;
}

/** "2026-06-17" (local date). */
export function isoDay(d: Date): string {
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

/** 0.5 → "50%" (Number columns with Percentage="TRUE"). */
export function percentText(value: any): string {
  if (value === null || value === undefined || value === '') { return ''; }
  const n: number = Number(value);
  return isFinite(n) ? `${Math.round(n * 100)}%` : String(value);
}
