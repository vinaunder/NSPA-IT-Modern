import * as React from 'react';
import { ChartControl, ChartType } from '@pnp/spfx-controls-react/lib/ChartControl';
import { ChartData, ChartOptions } from 'chart.js';

/**
 * PnP ChartControl (Chart.js 2.7) styled as the Figma ChartControl specimens (9:1150 / 9:1159 / 9:1168):
 * no legend or axis labels (the caption under the chart names the values), light gridlines, brand series.
 * The theme palette is off so the NSPA colours are used; the data table in the card is the accessible alternative.
 */

const GRID: string = '#E3EDF5';
const PRIMARY: string = '#004990';
const AREA: string = '#E7F2FC';
const TRACK: string = '#DCE8F4';
const SERIES: string[] = ['#004990', '#118ACB', '#7299C0', '#52667B', '#176348'];
const FONT: string = `'Inter', 'Segoe UI', sans-serif`;

export interface IChartProps {
  labels: string[];
  values: number[];
  /** Accessible name of the canvas; the visible caption and data table carry the details. */
  title: string;
}

/** Shared options: fills the 96 px card slot, no legend, tooltips in the NSPA font. */
function baseOptions(): ChartOptions {
  return {
    responsive: true,
    maintainAspectRatio: false,
    legend: { display: false },
    animation: { duration: 0 },
    tooltips: { titleFontFamily: FONT, bodyFontFamily: FONT, displayColors: false },
    layout: { padding: { left: 4, right: 8, top: 6, bottom: 2 } }
  };
}

/** Gridlines only: no axis line, ticks or labels (Figma shows three light rules). */
function gridAxes(): ChartOptions {
  return {
    scales: {
      xAxes: [{ display: true, gridLines: { display: false, drawBorder: false }, ticks: { display: false } }],
      yAxes: [{
        display: true,
        gridLines: { color: GRID, drawBorder: false, drawTicks: false, zeroLineColor: GRID },
        ticks: { display: false, beginAtZero: true, maxTicksLimit: 3 }
      }]
    }
  };
}

function chart(type: ChartType, title: string, data: ChartData, options: ChartOptions): JSX.Element {
  return (
    <ChartControl type={type} data={data} options={options} useTheme={false}
      accessibility={{ enable: false, alternateText: title }} />
  );
}

/** One coloured bar per category. */
export function BarChart(props: IChartProps): JSX.Element {
  const data: ChartData = {
    labels: props.labels,
    datasets: [{
      label: props.title,
      data: props.values,
      backgroundColor: props.values.map((v: number, i: number) => SERIES[i % SERIES.length]),
      borderWidth: 0
    }]
  };
  const options: ChartOptions = { ...baseOptions(), ...gridAxes() };
  (options.scales.xAxes[0] as any).barPercentage = 0.5;
  (options.scales.xAxes[0] as any).categoryPercentage = 0.9;
  return chart(ChartType.Bar, props.title, data, options);
}

/** Straight line with a light area fill and a marker on the last value. */
export function LineChart(props: IChartProps): JSX.Element {
  const last: number = props.values.length - 1;
  const data: ChartData = {
    labels: props.labels,
    datasets: [{
      label: props.title,
      data: props.values,
      fill: 'start',
      backgroundColor: AREA,
      borderColor: PRIMARY,
      borderWidth: 3,
      lineTension: 0,
      pointRadius: props.values.map((v: number, i: number) => i === last ? 4 : 0),
      pointHoverRadius: 5,
      pointBackgroundColor: PRIMARY,
      pointBorderWidth: 0
    } as any]
  };
  const options: ChartOptions = { ...baseOptions(), ...gridAxes() };
  options.scales.yAxes[0].ticks.beginAtZero = false;
  return chart(ChartType.Line, props.title, data, options);
}

/** Donut: the first value is the highlighted share (e.g. "On track"), the rest is the track. */
export function DonutChart(props: IChartProps): JSX.Element {
  const data: ChartData = {
    labels: props.labels,
    datasets: [{
      label: props.title,
      data: props.values,
      backgroundColor: props.values.map((v: number, i: number) => i === 0 ? PRIMARY : (i === 1 ? TRACK : SERIES[i % SERIES.length])),
      borderWidth: 0
    }]
  };
  const options: ChartOptions = { ...baseOptions(), cutoutPercentage: 66, rotation: -0.5 * Math.PI } as ChartOptions;
  return chart(ChartType.Doughnut, props.title, data, options);
}
