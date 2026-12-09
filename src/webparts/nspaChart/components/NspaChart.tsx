import * as React from 'react';
import styles from './NspaChart.module.scss';
import { ChartCard, formatValue } from '../../../components/ChartCard/ChartCard';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { ChartKind, IChartPoint } from '../../../models/chart/ChartSeries';

export interface INspaChartProps {
  eyebrow: string;
  title: string;
  chartTitle: string;
  /** Text or tokens: {total}, {average}, {max}, {min}, {count}. */
  headline: string;
  kind: ChartKind;
  points: IChartPoint[];
  unit: string;
  height: number;
  showAxes: boolean;
  showCaption: boolean;
  instanceId: string;
}

/** "{total} items" → "24 items". Tokens take the unit, e.g. {average} with "%" → "41.5%". */
export function resolveHeadline(headline: string, points: IChartPoint[], unit: string): string {
  if (!headline) { return ''; }
  const values: number[] = points.map((p: IChartPoint) => p.value);
  const total: number = values.reduce((a: number, b: number) => a + b, 0);
  const tokens: { [token: string]: string } = {
    total: formatValue(total) + unit,
    average: (values.length ? formatValue(total / values.length) : '0') + unit,
    max: (values.length ? formatValue(Math.max.apply(Math, values)) : '0') + unit,
    min: (values.length ? formatValue(Math.min.apply(Math, values)) : '0') + unit,
    count: String(values.length)
  };
  return headline.replace(/\{(total|average|max|min|count)\}/g, (m: string, token: string) => tokens[token]);
}

/**
 * Figma: NSPA / SPFx / Chart (9:1150 / 9:1159 / 9:1168) as a single web part: optional
 * editorial heading, then one ChartCard of the chart type picked in the property pane.
 */
export default class NspaChart extends React.Component<INspaChartProps, {}> {
  public render(): React.ReactElement<INspaChartProps> {
    const p: INspaChartProps = this.props;
    const round: boolean = p.kind === 'donut' || p.kind === 'pie';
    return (
      <section className={styles.nspaChart}>
        {p.title && <SectionHeading eyebrow={p.eyebrow} title={p.title} />}
        <ChartCard
          title={p.chartTitle}
          value={resolveHeadline(p.headline, p.points, p.unit || '')}
          kind={p.kind}
          points={p.points}
          unit={p.unit}
          height={p.height}
          showAxes={p.showAxes && !round}
          showCaption={p.showCaption}
          tableId={`${p.instanceId}-table`} />
      </section>
    );
  }
}
