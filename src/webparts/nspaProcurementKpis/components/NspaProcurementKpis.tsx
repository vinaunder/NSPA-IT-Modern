import * as React from 'react';
import styles from './NspaProcurementKpis.module.scss';
import { ChartCard } from '../../../components/ChartCard/ChartCard';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';

import { IKpi } from '../../../models/kpis/Kpi';
import { parsePoints } from '../../../models/chart/ChartSeries';

export interface INspaProcurementKpisProps {
  eyebrow: string;
  title: string;
  kpis: IKpi[];
  instanceId: string;
}

/**
 * Figma: ChartControl · Procurement dashboard (9:1175). Every chart has a visible
 * text summary plus a toggleable data table as the accessible alternative (ChartCard).
 */
export default class NspaProcurementKpis extends React.Component<INspaProcurementKpisProps, {}> {
  public render(): React.ReactElement<INspaProcurementKpisProps> {
    return (
      <section className={styles.nspaProcurementKpis}>
        {this.props.title && <SectionHeading eyebrow={this.props.eyebrow} title={this.props.title} />}
        <div className={styles.grid}>
          {this.props.kpis.map((kpi: IKpi, i: number) =>
            <div key={i} className={styles.cell}><ChartCard title={kpi.title} value={kpi.value} kind={kpi.kind}
              points={parsePoints(kpi.labels, kpi.values)} unit={kpi.unit} tableId={`${this.props.instanceId}-table${i}`} /></div>)}
        </div>
      </section>
    );
  }
}
