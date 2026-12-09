import * as React from 'react';
import * as strings from 'NspaCommonStrings';
import styles from './ChartCard.module.scss';
import { Chart } from '../Chart/Chart';
import { ChartKind, IChartPoint } from '../../models/chart/ChartSeries';
import { formatNumber } from '../../common/format';

export interface IChartCardProps {
  /** Card title, e.g. "Opportunities by type". */
  title: string;
  /** Headline value, e.g. "24" or "82%". Empty = not shown. */
  value?: string;
  kind: ChartKind;
  points: IChartPoint[];
  /** Appended to the values in the caption, tooltips and table. */
  unit?: string;
  /** Chart height in px; 96 = the Figma card slot. */
  height?: number;
  /** Category and value labels on the axes. */
  showAxes?: boolean;
  /** "RFP 12 · FBO 7 · NPO 5" under the chart (default true). */
  showCaption?: boolean;
  /** Unique id for the data table (aria-controls). */
  tableId: string;
  /** Extra class on the card (layout of the parent). */
  className?: string;
}

export interface IChartCardState {
  showTable: boolean;
}

/**
 * Figma: NSPA / SPFx / Chart (9:1150 / 9:1159 / 9:1168) — title, headline value, chart,
 * caption with the values and a toggleable data table as the accessible alternative.
 */
export class ChartCard extends React.Component<IChartCardProps, IChartCardState> {
  constructor(props: IChartCardProps) {
    super(props);
    this.state = { showTable: false };
  }

  public render(): React.ReactElement<IChartCardProps> {
    const p: IChartCardProps = this.props;
    const unit: string = p.unit || '';
    const labels: string[] = p.points.map((pt: IChartPoint) => pt.label);
    const values: number[] = p.points.map((pt: IChartPoint) => pt.value);
    const showTable: boolean = this.state.showTable;
    const accessibleName: string = p.value ? `${p.title}: ${p.value}` : p.title;
    return (
      <figure className={p.className ? `${styles.card} ${p.className}` : styles.card}>
        {p.title && <figcaption className={styles.title}>{p.title}</figcaption>}
        {p.value && <p className={styles.value}>{p.value}</p>}
        <div className={styles.chart} style={{ height: `${p.height || 96}px` }}>
          <Chart kind={p.kind} labels={labels} values={values} title={accessibleName} unit={unit} showAxes={p.showAxes} />
        </div>
        {p.showCaption !== false &&
          <p className={styles.caption}>{p.points.map((pt: IChartPoint) => `${pt.label} ${formatValue(pt.value)}${unit}`).join(' · ')}</p>}
        <button type='button' className={styles.tableToggle} aria-expanded={showTable} aria-controls={p.tableId}
          onClick={() => this.setState({ showTable: !showTable })}>
          {showTable ? strings.ChartHideTable : strings.ChartShowTable}
        </button>
        <table id={p.tableId} className={styles.table} hidden={!showTable}>
          <caption className={styles.srOnly}>{p.title}</caption>
          <thead><tr><th scope='col'>{strings.ChartCategory}</th><th scope='col'>{strings.ChartValue}</th></tr></thead>
          <tbody>
            {p.points.map((pt: IChartPoint, i: number) =>
              <tr key={i}><th scope='row'>{pt.label}</th><td>{`${formatValue(pt.value)}${unit}`}</td></tr>)}
          </tbody>
        </table>
      </figure>
    );
  }
}

/** 1234.5 → "1,234.5" (at most two decimals). */
export function formatValue(value: number): string {
  const rounded: number = Math.round(value * 100) / 100;
  const integer: number = rounded < 0 ? Math.ceil(rounded) : Math.floor(rounded);
  const decimals: string = String(rounded).split('.')[1];
  const sign: string = rounded < 0 && integer === 0 ? '-' : '';
  return `${sign}${formatNumber(integer)}${decimals ? `.${decimals}` : ''}`;
}
