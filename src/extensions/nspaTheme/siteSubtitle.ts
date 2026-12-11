/**
 * Line under the site title in the modern header (Figma 9:205). nspa-modern.css draws it as
 * [data-automationid="SiteHeaderTitle"]::after { content: var(--nspa-site-subtitle, "…") }, and the
 * NSPA Theme customizer sets the variable on <html> from the site description.
 */
export const SITE_SUBTITLE_VARIABLE: string = '--nspa-site-subtitle';

/** Used when the site has no description (and no siteSubtitle property). */
export const DEFAULT_SITE_SUBTITLE: string = 'NATO Support and Procurement Agency';

/**
 * Text to show: the site description, else the fallback. Line breaks and repeated spaces become one space,
 * as the header has a single line.
 */
export function siteSubtitleText(description: string, fallback?: string): string {
  const text: string = (description || '').replace(/\s+/g, ' ').trim();
  if (text) { return text; }
  return fallback === undefined || fallback === null ? DEFAULT_SITE_SUBTITLE : fallback.trim();
}

/** The text as a CSS string token for "content": quoted, with \ and " escaped. */
export function cssString(text: string): string {
  return '"' + (text || '').replace(/\\/g, '\\\\').replace(/"/g, '\\"') + '"';
}
