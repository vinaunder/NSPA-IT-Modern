import * as React from 'react';

/**
 * SVG charts reproducing the Figma ChartControl specimens (9:1150 / 9:1159 / 9:1168).
 * PnP ChartControl is not part of the PnP v1 releases compatible with SPFx 1.4.1,
 * so these are lightweight, dependency-free React components.
 * Geometry: 248 × 96 viewBox, gridlines at y = 26 / 53 / 80, plot from x = 12 to 236.
 */

const W: number = 248;
const H: number = 96;
const LEFT: number = 12;
const RIGHT: number = 236;
const BASE: number = 80;   // bottom gridline
const TOP: number = 19;    // tallest bar top
const GRID: string = '#E3EDF5';
const SERIES: string[] = ['#004990', '#118ACB', '#7299C0', '#52667B', '#176348'];

export interface IChartProps {
  labels: string[];
  values: number[];
  /** Accessible name; the visible caption and data table carry the details. */
  title: string;
}

function gridlines(): JSX.Element {
  return <path key='grid' d={`M${LEFT} 26H${RIGHT}M${LEFT} 53H${RIGHT}M${LEFT} ${BASE}H${RIGHT}`} stroke={GRID} />;
}

function frame(title: string, children: JSX.Element[]): JSX.Element {
  return (
    <svg width='100%' height={H} viewBox={`0 0 ${W} ${H}`} preserveAspectRatio='xMidYMid meet'
      role='img' aria-label={title} focusable='false'>
      {children}
    </svg>
  );
}

/** Bars 34 px wide with 3 px corner radius, evenly distributed. */
export function BarChart(props: IChartProps): JSX.Element {
  const max: number = Math.max.apply(Math, props.values.concat([1]));
  const n: number = props.values.length || 1;
  const slot: number = (RIGHT - LEFT) / n;
  const barWidth: number = Math.min(34, slot * 0.6);
  const bars: JSX.Element[] = props.values.map((v: number, i: number) => {
    const h: number = Math.max(2, (v / max) * (BASE - TOP));
    const x: number = LEFT + slot * i + (slot - barWidth) / 2;
    return <rect key={i} x={x} y={BASE - h} width={barWidth} height={h} rx={3} ry={3} fill={SERIES[i % SERIES.length]} />;
  });
  return frame(props.title, [gridlines()].concat(bars));
}

/** Line with a light area fill and an end marker. Highest value maps to y = 24, lowest to y = 68. */
export function LineChart(props: IChartProps): JSX.Element {
  const v: number[] = props.values;
  if (!v.length) { return frame(props.title, [gridlines()]); }
  const max: number = Math.max.apply(Math, v);
  const min: number = Math.min.apply(Math, v);
  const span: number = max - min || 1;
  const xEnd: number = 227;
  const step: number = v.length > 1 ? (xEnd - LEFT) / (v.length - 1) : 0;
  const pts: number[][] = v.map((value: number, i: number) => [LEFT + step * i, 24 + ((max - value) / span) * 44]);
  const line: string = pts.map((p: number[], i: number) => `${i ? 'L' : 'M'}${p[0]} ${p[1]}`).join('');
  const last: number[] = pts[pts.length - 1];
  return frame(props.title, [
    gridlines(),
    <path key='area' d={`${line}V${BASE}H${LEFT}Z`} fill='#E7F2FC' />,
    <path key='line' d={line} stroke='#004990' strokeWidth={3} fill='none' />,
    <circle key='end' cx={last[0]} cy={last[1]} r={4} fill='#004990' />
  ]);
}

/** Donut: radius 31, 12 px stroke; first value is the highlighted share (e.g. "On track"). */
export function DonutChart(props: IChartProps): JSX.Element {
  const total: number = props.values.reduce((a: number, b: number) => a + b, 0) || 1;
  const share: number = Math.min(0.9999, (props.values[0] || 0) / total);
  const cx: number = W / 2;
  const cy: number = 48;
  const r: number = 31;
  // Arc starts at 12 o'clock and runs clockwise
  const angle: number = share * 2 * Math.PI;
  const endX: number = cx + r * Math.sin(angle);
  const endY: number = cy - r * Math.cos(angle);
  const largeArc: number = share > 0.5 ? 1 : 0;
  return frame(props.title, [
    <circle key='track' cx={cx} cy={cy} r={r} stroke='#DCE8F4' strokeWidth={12} fill='none' />,
    <path key='arc' d={`M${cx} ${cy - r}A${r} ${r} 0 ${largeArc} 1 ${endX} ${endY}`} stroke='#004990' strokeWidth={12} fill='none' />
  ]);
}
