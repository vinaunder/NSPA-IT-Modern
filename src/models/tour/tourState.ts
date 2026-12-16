/**
 * Rules of the NSPA Welcome tour that do not need SharePoint: which key records that a user has seen a
 * tour version, when the tour opens by itself, and moving between steps.
 */

/** "1" → "tour-v1". Changing the version in the property pane shows the tour again to everyone. */
export function tourKey(version: string): string {
  const v: string = String(version === undefined || version === null ? '' : version).trim().replace(/\s+/g, '-');
  return `tour-v${v || '1'}`;
}

/** Browser cache of "seen", per site, user and tour version (avoids a request on every visit). */
export function seenStorageKey(webId: string, loginName: string, version: string): string {
  return `nspa-tour:${(webId || '').replace(/[{}]/g, '').toLowerCase()}:${(loginName || '').toLowerCase()}:${tourKey(version)}`;
}

export interface ITourOpenState {
  stepCount: number;
  /** Page in edit mode: never opens by itself (the editor uses "Preview"). */
  isEditMode: boolean;
  seenInBrowser: boolean;
  /** undefined while unknown (request pending or failed). */
  seenOnServer?: boolean;
}

/** The tour opens by itself only in view mode, with steps, for a user who has not seen this version. */
export function shouldOpenTour(s: ITourOpenState): boolean {
  if (s.isEditMode || s.stepCount < 1 || s.seenInBrowser) { return false; }
  return s.seenOnServer === false;
}

/** Next / previous step, kept between 0 and the last step. */
export function moveStep(current: number, delta: number, stepCount: number): number {
  if (stepCount < 1) { return 0; }
  const next: number = (Math.floor(current) || 0) + delta;
  return Math.min(Math.max(0, next), stepCount - 1);
}

export function isLastStep(current: number, stepCount: number): boolean {
  return stepCount < 1 || current >= stepCount - 1;
}

/** OData filter for the current user's completion of a tour version (Title = key, AuthorId = user). */
export function completionFilter(key: string, userId: number): string {
  return `Title eq '${String(key).replace(/'/g, "''")}' and AuthorId eq ${Math.floor(userId) || 0}`;
}
