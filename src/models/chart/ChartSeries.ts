/**
 * Chart types and data shared by the chart web parts (NSPA Chart, NSPA Procurement KPIs).
 * Figma: NSPA / SPFx / ChartControl (9:1175), variants Chart=Bars / Line / Donut;
 * horizontal bars and pie are the same specimens with the axes swapped / no cut-out.
 */

export type ChartKind = 'bars' | 'hbars' | 'line' | 'donut' | 'pie';

export const CHART_KINDS: ChartKind[] = ['bars', 'hbars', 'line', 'donut', 'pie'];

/** One category of the chart: "RFP" → 12. */
export interface IChartPoint {
  label: string;
  value: number;
}

export function isChartKind(value: string): boolean {
  return CHART_KINDS.indexOf(value as ChartKind) >= 0;
}

/** "RFP,FBO,NPO" + "12,7,5" → points (labels beyond the values are dropped; bad numbers count as 0). */
export function parsePoints(labels: string, values: string): IChartPoint[] {
  const v: number[] = (values || '').split(',')
    .filter((s: string) => s.trim() !== '')
    .map((s: string) => parseFloat(s) || 0);
  const l: string[] = (labels || '').split(',').map((s: string) => s.trim());
  return v.map((value: number, i: number) => ({ label: l[i] || `${i + 1}`, value }));
}
