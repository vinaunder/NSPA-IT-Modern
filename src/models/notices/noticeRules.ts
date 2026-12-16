import { ISiteNotice, NOTICE_TYPES, NoticeType } from './SiteNotice';

/** Rules of the site notices that do not need SharePoint (which notices show, in which order). */

function time(iso: string): number {
  const t: number = iso ? new Date(iso).getTime() : NaN;
  return isNaN(t) ? undefined : t;
}

/** Shown now: has a message, "Show from" reached (or empty) and "Show until" not passed (or empty). */
export function isActive(notice: ISiteNotice, now: Date): boolean {
  if (!notice || !(notice.message || '').trim()) { return false; }
  const n: number = now.getTime();
  const from: number = time(notice.showFrom);
  const until: number = time(notice.showUntil);
  return (from === undefined || from <= n) && (until === undefined || until >= n);
}

/** Critical notices can never be closed. */
export function canDismiss(notice: ISiteNotice): boolean {
  return !!notice && notice.dismissible && notice.type !== 'Critical';
}

/** Key of a closed notice: an edit (new Modified) shows it again. */
export function dismissKey(notice: ISiteNotice): string {
  return `${notice.id}:${notice.modified || ''}`;
}

function rank(type: NoticeType): number {
  const i: number = NOTICE_TYPES.indexOf(type);
  return i < 0 ? NOTICE_TYPES.length : i;
}

/**
 * Notices to show: active, not closed by the user, most severe first (Critical, Warning, Maintenance,
 * Information), then the one that started last; at most `max`.
 */
export function visibleNotices(notices: ISiteNotice[], now: Date, dismissed: string[], max: number = 3): ISiteNotice[] {
  const closed: string[] = dismissed || [];
  return (notices || [])
    .filter((n: ISiteNotice) => isActive(n, now) && !(canDismiss(n) && closed.indexOf(dismissKey(n)) >= 0))
    .sort((a: ISiteNotice, b: ISiteNotice) =>
      rank(a.type) - rank(b.type) || (time(b.showFrom || b.modified) || 0) - (time(a.showFrom || a.modified) || 0))
    .slice(0, Math.max(0, max));
}

/** Closed keys still worth keeping (notices that still exist), so the browser storage does not grow forever. */
export function pruneDismissed(dismissed: string[], notices: ISiteNotice[]): string[] {
  const keys: string[] = (notices || []).map(dismissKey);
  return (dismissed || []).filter((k: string) => keys.indexOf(k) >= 0);
}
