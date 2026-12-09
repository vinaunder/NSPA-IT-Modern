import { IListSchema } from '../ListSchema';
import { ChartKind } from '../chart/ChartSeries';

/** List: Procurement KPIs — web part "NSPA Procurement KPIs". One item per chart. */

export interface IKpi {
  title: string;
  /** Headline value, e.g. "24", "12 days", "82%". */
  value: string;
  kind: ChartKind;
  /** Comma separated, e.g. "RFP,FBO,NPO". */
  labels: string;
  /** Comma separated numbers, e.g. "12,7,5". */
  values: string;
  /** Unit appended in the caption and data table, e.g. "%" or " days". */
  unit?: string;
}

export const KPI_FIELDS: { value: string; chartType: string; labels: string; values: string; unit: string; sortOrder: string } = {
  value: 'NspaKpiValue',
  chartType: 'NspaChartType',
  labels: 'NspaChartLabels',
  values: 'NspaChartValues',
  unit: 'NspaUnit',
  sortOrder: 'NspaSortOrder'
};

const F: typeof KPI_FIELDS = KPI_FIELDS;

const KIND_BY_CHOICE: { [choice: string]: ChartKind } = { Bars: 'bars', 'Horizontal bars': 'hbars', Line: 'line', Donut: 'donut', Pie: 'pie' };

export const KPIS_LIST: IListSchema<IKpi> = {
  key: 'kpis',
  title: 'Procurement KPIs',
  url: 'Lists/ProcurementKPIs',
  baseTemplate: 100,
  fields: [
    { name: F.value, displayName: 'Headline value', type: 'Text', required: true, description: 'e.g. 24, 12 days, 82%' },
    { name: F.chartType, displayName: 'Chart', type: 'Choice', required: true, choices: ['Bars', 'Horizontal bars', 'Line', 'Donut', 'Pie'] },
    { name: F.labels, displayName: 'Labels', type: 'Text', required: true, description: 'Comma separated: RFP,FBO,NPO' },
    { name: F.values, displayName: 'Values', type: 'Text', required: true, description: 'Comma separated numbers: 12,7,5' },
    { name: F.unit, displayName: 'Unit', type: 'Text', description: 'e.g. % or " days"' },
    { name: F.sortOrder, displayName: 'Order', type: 'Number' }
  ],
  requiredFields: [F.value, F.chartType, F.labels, F.values],
  select: ['Title', F.value, F.chartType, F.labels, F.values, F.unit],
  orderBy: `${F.sortOrder} asc`,
  fromItem: (row: any): IKpi => ({
    title: row.Title,
    value: row[F.value] || '',
    kind: KIND_BY_CHOICE[row[F.chartType]] || 'bars',
    labels: row[F.labels] || '',
    values: row[F.values] || '',
    unit: row[F.unit] || undefined
  })
};
