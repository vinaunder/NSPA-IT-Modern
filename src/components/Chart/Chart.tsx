import * as React from 'react';
import { ChartControl, ChartType } from '@pnp/spfx-controls-react/lib/ChartControl';
import { ChartData, ChartOptions } from 'chart.js';

import { ChartKind } from '../../models/chart/ChartSeries';

/**
 * PnP ChartControl (Chart.js 2.7) styled as the Figma ChartControl specimens (9:1150 / 9:1159 / 9:1168):
 * no legend (the caption under the chart names the values), light gridlines, brand series.
 * The theme palette is off so the NSPA colours are used; the data table of ChartCard is the accessible alternative.
 * Horizontal bars and pie reuse the Bars / Donut specimens. With `showAxes` the category and value
 * labels are drawn too (charts taller than the 96 px Figma card slot).
 */

const GRID: string = '#E3EDF5';
const PRIMARY: string = '#004990';
const AREA: string = '#E7F2FC';
const TRACK: string = '#DCE8F4';
const MUTED: string = '#52667B';
/** Brand series (Figma) followed by the remaining NSPA tokens, for charts with more categories. */
const SERIES: string[] = ['#004990', '#118ACB', '#7299C0', '#52667B', '#176348', '#102B49', '#BBD3EB', '#7D4500', '#9C2738'];
const FONT: string = `'Inter', 'Segoe UI', sans-serif`;

export interface IChartProps {
  kind: ChartKind;
  labels: string[];
  values: number[];
  /** Accessible name of the canvas; the visible caption and data table carry the details. */
  title: string;
  /** Appended to the values in the tooltips, e.g. "%" or " days". */
  unit?: string;
  /** Category and value labels on the axes (bars / line only). */
  showAxes?: boolean;
}

function seriesColor(i: number): string {
  return SERIES[i % SERIES.length];
}

/** Shared options: fills the slot, no legend, tooltips "label: value unit" in the NSPA font. */
function baseOptions(props: IChartProps): ChartOptions {
  const unit: string = props.unit || '';
  return {
    responsive: true,
    maintainAspectRatio: false,
    legend: { display: false },
    animation: { duration: 0 },
    tooltips: {
      titleFontFamily: FONT,
      bodyFontFamily: FONT,
      displayColors: false,
      callbacks: {
        title: (items: any[]) => items.length ? props.labels[items[0].index] : '',
        label: (item: any) => `${props.values[item.index]}${unit}`
      }
    } as any,
    layout: { padding: { left: 4, right: 8, top: 6, bottom: 2 } }
  };
}

/**
 * Category axis + value axis. Without labels: gridlines only (Figma shows three light rules);
 * with labels: muted 11 px ticks.
 */
function axes(showLabels: boolean, horizontal: boolean): ChartOptions {
  const ticks: any = { display: showLabels, fontFamily: FONT, fontSize: 11, fontColor: MUTED };
  const category: any = {
    display: true,
    gridLines: { display: false, drawBorder: false },
    ticks: { ...ticks, autoSkip: true, maxRotation: 0 },
    barPercentage: 0.5,
    categoryPercentage: 0.9
  };
  const value: any = {
    display: true,
    gridLines: { color: GRID, drawBorder: false, drawTicks: false, zeroLineColor: GRID },
    ticks: { ...ticks, beginAtZero: true, maxTicksLimit: showLabels ? 5 : 3, padding: showLabels ? 6 : 0 }
  };
  return { scales: horizontal ? { xAxes: [value], yAxes: [category] } : { xAxes: [category], yAxes: [value] } };
}

function render(type: ChartType, props: IChartProps, data: ChartData, options: ChartOptions): JSX.Element {
  // PnP ChartControl redraws with the previous data when its props change: a new key remounts it
  const key: string = JSON.stringify([props.kind, props.labels, props.values, props.unit, !!props.showAxes]);
  return (
    <ChartControl key={key} type={type} data={data} options={options} useTheme={false}
      accessibility={{ enable: false, alternateText: props.title }} />
  );
}

/** One coloured bar per category (vertical or horizontal). */
function barChart(props: IChartProps, horizontal: boolean): JSX.Element {
  const data: ChartData = {
    labels: props.labels,
    datasets: [{
      label: props.title,
      data: props.values,
      backgroundColor: props.values.map((v: number, i: number) => seriesColor(i)),
      borderWidth: 0
    }]
  };
  const options: ChartOptions = { ...baseOptions(props), ...axes(!!props.showAxes, horizontal) };
  return render(horizontal ? ChartType.HorizontalBar : ChartType.Bar, props, data, options);
}

/** Straight line with a light area fill and a marker on the last value. */
function lineChart(props: IChartProps): JSX.Element {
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
      pointHitRadius: 8,
      pointHoverRadius: 5,
      pointBackgroundColor: PRIMARY,
      pointBorderWidth: 0
    } as any]
  };
  const options: ChartOptions = { ...baseOptions(props), ...axes(!!props.showAxes, false) };
  // Trends: the scale follows the values (Figma), unless the axis is labelled
  options.scales.yAxes[0].ticks.beginAtZero = !!props.showAxes;
  return render(ChartType.Line, props, data, options);
}

/**
 * Donut: with two values the first is the highlighted share (e.g. "On track") and the second the
 * track (Figma); with more values each slice takes a series colour. Pie: same, no cut-out, series colours.
 */
function roundChart(props: IChartProps, donut: boolean): JSX.Element {
  const share: boolean = donut && props.values.length === 2;
  const data: ChartData = {
    labels: props.labels,
    datasets: [{
      label: props.title,
      data: props.values,
      backgroundColor: props.values.map((v: number, i: number) => share && i === 1 ? TRACK : seriesColor(i)),
      borderWidth: share ? 0 : 1,
      borderColor: '#FFFFFF'
    } as any]
  };
  const options: ChartOptions = { ...baseOptions(props), cutoutPercentage: donut ? 66 : 0, rotation: -0.5 * Math.PI } as ChartOptions;
  return render(donut ? ChartType.Doughnut : ChartType.Pie, props, data, options);
}

/** The chart of the given kind. */
export function Chart(props: IChartProps): JSX.Element {
  switch (props.kind) {
    case 'hbars': return barChart(props, true);
    case 'line': return lineChart(props);
    case 'donut': return roundChart(props, true);
    case 'pie': return roundChart(props, false);
    default: return barChart(props, false);
  }
}
