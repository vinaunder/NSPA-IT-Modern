/**
 * OData filter of the PnP list picker for several base templates (visible lists only: the filter replaces
 * the picker's own includeHidden / baseTemplate options). undefined for none.
 */
export function listPickerFilter(baseTemplates: number[]): string {
  const templates: number[] = (baseTemplates || []).filter((t: number, i: number, all: number[]) =>
    typeof t === 'number' && isFinite(t) && all.indexOf(t) === i);
  if (!templates.length) { return undefined; }
  return `Hidden eq false and (${templates.map((t: number) => `BaseTemplate eq ${t}`).join(' or ')})`;
}
