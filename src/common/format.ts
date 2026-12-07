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
