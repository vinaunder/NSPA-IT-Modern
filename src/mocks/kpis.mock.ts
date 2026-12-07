import { IKpi } from '../models/kpis/Kpi';

/** Sample metrics from the Figma file. Define the reporting period before publishing real figures. */
export function kpisMock(): IKpi[] {
  return [
    { title: 'Opportunities by type', value: '24', kind: 'bars', labels: 'RFP,FBO,NPO', values: '12,7,5' },
    { title: 'Average review time', value: '12 days', kind: 'line', labels: 'Jan,Feb,Mar,Apr,May', values: '19,17,15,14,12' },
    { title: 'Aged opportunities', value: '82%', kind: 'donut', labels: 'On track,Overdue', values: '82,18', unit: '%' }
  ];
}
