import * as React from 'react';
import * as strings from 'NspaProcurementKpisWebPartStrings';
import styles from './NspaProcurementKpis.module.scss';
import { BarChart, LineChart, DonutChart, IChartProps } from './Charts';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';

import { IKpi } from '../../../models/kpis/Kpi';

export interface INspaProcurementKpisProps {
  eyebrow: string;
  title: string;
  kpis: IKpi[];
  instanceId: string;
}

export interface INspaProcurementKpisState {
  /** Index of the KPI whose data table is shown. */
  table?: number;
}

function parse(kpi: IKpi): { labels: string[]; values: number[] } {
  const labels: string[] = (kpi.labels || '').split(',').map((s: string) => s.trim());
  const values: number[] = (kpi.values || '').split(',').map((s: string) => parseFloat(s) || 0);
  return { labels: labels.slice(0, values.length), values };
}

/**
 * Figma: ChartControl · Procurement dashboard (9:1175). Every chart has a visible
 * text summary plus a toggleable data table as the accessible alternative.
 */
export default class NspaProcurementKpis extends React.Component<INspaProcurementKpisProps, INspaProcurementKpisState> {
  constructor(props: INspaProcurementKpisProps) {
    super(props);
    this.state = {};
  }

  public render(): React.ReactElement<INspaProcurementKpisProps> {
    return (
      <section className={styles.nspaProcurementKpis}>
        {this.props.title && <SectionHeading eyebrow={this.props.eyebrow} title={this.props.title} />}
        <div className={styles.grid}>
          {this.props.kpis.map((kpi: IKpi, i: number) => this._renderKpi(kpi, i))}
        </div>
      </section>
    );
  }

  private _renderKpi(kpi: IKpi, i: number): JSX.Element {
    const data: { labels: string[]; values: number[] } = parse(kpi);
    const unit: string = kpi.unit || '';
    const chartProps: IChartProps = { labels: data.labels, values: data.values, title: `${kpi.title}: ${kpi.value}` };
    const caption: string = data.labels.map((l: string, j: number) => `${l} ${data.values[j]}${unit}`).join(' · ');
    const tableId: string = `${this.props.instanceId}-table${i}`;
    const showTable: boolean = this.state.table === i;
    return (
      <figure key={i} className={styles.card}>
        <figcaption className={styles.kpiTitle}>{kpi.title}</figcaption>
        <p className={styles.value}>{kpi.value}</p>
        <div className={styles.chart}>
          {kpi.kind === 'line' ? LineChart(chartProps) : kpi.kind === 'donut' ? DonutChart(chartProps) : BarChart(chartProps)}
        </div>
        <p className={styles.caption}>{caption}</p>
        <button type='button' className={styles.tableToggle} aria-expanded={showTable} aria-controls={tableId}
          onClick={() => this.setState({ table: showTable ? undefined : i })}>
          {showTable ? strings.HideTable : strings.ShowTable}
        </button>
        <table id={tableId} className={styles.table} hidden={!showTable}>
          <caption className={styles.srOnly}>{kpi.title}</caption>
          <thead><tr><th scope='col'>{strings.Category}</th><th scope='col'>{strings.Value}</th></tr></thead>
          <tbody>
            {data.labels.map((l: string, j: number) =>
              <tr key={j}><th scope='row'>{l}</th><td>{`${data.values[j]}${unit}`}</td></tr>)}
          </tbody>
        </table>
      </figure>
    );
  }
}
