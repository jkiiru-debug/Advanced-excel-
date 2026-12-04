import React, { useState } from 'react';

export type ChartKind = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'histogram';

export interface ChartDataPoint {
  label: string;
  value: number;
  rowIndex: number;
}

interface AnalyticsChartsProps {
  chartType: ChartKind;
  title: string;
  points: ChartDataPoint[];
  svgRef?: React.RefObject<SVGSVGElement | null>;
}

const PALETTE = [
  '#059669',
  '#0284c7',
  '#d97706',
  '#7c3aed',
  '#db2777',
  '#0d9488',
  '#ea580c',
  '#4f46e5',
];

export const AnalyticsCharts: React.FC<AnalyticsChartsProps> = ({
  chartType,
  title,
  points,
  svgRef,
}) => {
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);

  if (points.length === 0) {
    return (
      <div className="h-72 flex items-center justify-center text-sm text-slate-500 dark:text-slate-400">
        No numeric series available for the selected columns.
      </div>
    );
  }

  const width = 760;
  const height = 310;
  const pad = { top: 24, right: 24, bottom: 52, left: 68 };
  const plotW = width - pad.left - pad.right;
  const plotH = height - pad.top - pad.bottom;

  if (chartType === 'pie' || chartType === 'doughnut') {
    const positive = points.filter((p) => p.value > 0).slice(0, 8);
    const total = positive.reduce((acc, p) => acc + p.value, 0) || 1;
    const cx = 220;
    const cy = 155;
    const outerR = 112;
    const innerR = chartType === 'doughnut' ? 62 : 0;

    let currentAngle = -Math.PI / 2;
    const slices = positive.map((p, idx) => {
      const angle = (p.value / total) * Math.PI * 2;
      const startAngle = currentAngle;
      const endAngle = currentAngle + angle;
      currentAngle = endAngle;

      const x1 = cx + outerR * Math.cos(startAngle);
      const y1 = cy + outerR * Math.sin(startAngle);
      const x2 = cx + outerR * Math.cos(endAngle);
      const y2 = cy + outerR * Math.sin(endAngle);
      const largeArc = angle > Math.PI ? 1 : 0;

      let d = '';
      if (innerR > 0) {
        const ix1 = cx + innerR * Math.cos(endAngle);
        const iy1 = cy + innerR * Math.sin(endAngle);
        const ix2 = cx + innerR * Math.cos(startAngle);
        const iy2 = cy + innerR * Math.sin(startAngle);
        d = `M ${x1} ${y1} A ${outerR} ${outerR} 0 ${largeArc} 1 ${x2} ${y2} L ${ix1} ${iy1} A ${innerR} ${innerR} 0 ${largeArc} 0 ${ix2} ${iy2} Z`;
      } else {
        d = `M ${cx} ${cy} L ${x1} ${y1} A ${outerR} ${outerR} 0 ${largeArc} 1 ${x2} ${y2} Z`;
      }

      return {
        ...p,
        d,
        color: PALETTE[idx % PALETTE.length],
        pct: Math.round((p.value / total) * 1000) / 10,
      };
    });

    return (
      <div className="relative">
        <svg ref={svgRef} viewBox={`0 0 ${width} ${height}`} className="w-full h-auto" role="img" aria-label={title}>
          {slices.map((s, idx) => (
            <path
              key={s.label + idx}
              d={s.d}
              fill={s.color}
              opacity={hoveredIdx === null || hoveredIdx === idx ? 0.92 : 0.45}
              onMouseEnter={() => setHoveredIdx(idx)}
              onMouseLeave={() => setHoveredIdx(null)}
              className="transition-opacity cursor-pointer"
            />
          ))}
          {chartType === 'doughnut' && (
            <text
              x={cx}
              y={cy + 4}
              textAnchor="middle"
              className="fill-slate-800 dark:fill-slate-100 font-mono text-xs font-semibold"
            >
              {hoveredIdx !== null && slices[hoveredIdx]
                ? `${slices[hoveredIdx].pct}%`
                : total.toLocaleString()}
            </text>
          )}
          <g transform="translate(390, 36)">
            {slices.map((s, idx) => (
              <g
                key={s.label + idx}
                transform={`translate(0, ${idx * 28})`}
                onMouseEnter={() => setHoveredIdx(idx)}
                onMouseLeave={() => setHoveredIdx(null)}
                className="cursor-pointer"
              >
                <rect x={0} y={0} width={12} height={12} rx={3} fill={s.color} />
                <text x={20} y={10} className="fill-slate-700 dark:fill-slate-300 text-xs">
                  {s.label.slice(0, 22)} ({s.pct}%)
                </text>
              </g>
            ))}
          </g>
        </svg>
      </div>
    );
  }

  // Histogram bins
  let displayPoints = points;
  if (chartType === 'histogram') {
    const vals = points.map((p) => p.value);
    const min = Math.min(...vals);
    const max = Math.max(...vals);
    const bins = 7;
    const span = max - min || 1;
    const step = span / bins;
    const counts = Array.from({ length: bins }, () => 0);
    for (const v of vals) {
      const b = Math.min(bins - 1, Math.floor((v - min) / step));
      counts[b] += 1;
    }
    displayPoints = counts.map((count, i) => ({
      label: `${Math.round(min + i * step)}-${Math.round(min + (i + 1) * step)}`,
      value: count,
      rowIndex: i,
    }));
  }

  const values = displayPoints.map((p) => p.value);
  const rawMin = Math.min(0, ...values);
  const rawMax = Math.max(...values, 1);
  const range = rawMax - rawMin || 1;

  const yPos = (v: number) => pad.top + plotH - ((v - rawMin) / range) * plotH;
  const xStep = plotW / Math.max(displayPoints.length, 1);

  const linePath = displayPoints
    .map((p, i) => {
      const x = pad.left + xStep * i + xStep / 2;
      const y = yPos(p.value);
      return `${i === 0 ? 'M' : 'L'} ${x} ${y}`;
    })
    .join(' ');

  const areaPath = `${linePath} L ${pad.left + xStep * (displayPoints.length - 1) + xStep / 2} ${yPos(0)} L ${pad.left + xStep / 2} ${yPos(0)} Z`;

  return (
    <div className="relative">
      <svg ref={svgRef} viewBox={`0 0 ${width} ${height}`} className="w-full h-auto" role="img" aria-label={title}>
        {/* Horizontal grid lines */}
        {[0, 0.25, 0.5, 0.75, 1].map((t) => {
          const val = rawMin + range * t;
          const y = yPos(val);
          return (
            <g key={t}>
              <line
                x1={pad.left}
                x2={width - pad.right}
                y1={y}
                y2={y}
                stroke="currentColor"
                className="text-slate-200 dark:text-slate-800"
                strokeDasharray="3 3"
              />
              <text
                x={pad.left - 8}
                y={y + 4}
                textAnchor="end"
                className="fill-slate-400 font-mono text-[10px]"
              >
                {Math.abs(val) >= 1000 ? `${(val / 1000).toFixed(1)}k` : Math.round(val * 10) / 10}
              </text>
            </g>
          );
        })}

        {/* Area */}
        {chartType === 'area' && <path d={areaPath} fill="#059669" opacity={0.18} />}

        {/* Line */}
        {(chartType === 'line' || chartType === 'area') && (
          <path d={linePath} fill="none" stroke="#059669" strokeWidth={2.5} strokeLinejoin="round" />
        )}

        {/* Bars / Scatter / Points */}
        {displayPoints.map((p, idx) => {
          const cx = pad.left + xStep * idx + xStep / 2;
          const y = yPos(p.value);
          const zeroY = yPos(0);
          const barW = Math.max(8, Math.min(38, xStep * 0.62));
          const isHovered = hoveredIdx === idx;

          return (
            <g
              key={p.label + idx}
              onMouseEnter={() => setHoveredIdx(idx)}
              onMouseLeave={() => setHoveredIdx(null)}
              className="cursor-pointer"
            >
              {(chartType === 'bar' || chartType === 'histogram') && (
                <rect
                  x={cx - barW / 2}
                  y={Math.min(y, zeroY)}
                  width={barW}
                  height={Math.max(2, Math.abs(zeroY - y))}
                  rx={3}
                  fill={chartType === 'histogram' ? '#0284c7' : '#059669'}
                  opacity={hoveredIdx === null || isHovered ? 0.9 : 0.45}
                />
              )}

              {(chartType === 'line' || chartType === 'area' || chartType === 'scatter') && (
                <circle
                  cx={cx}
                  cy={y}
                  r={chartType === 'scatter' ? 6 : isHovered ? 5.5 : 3.5}
                  fill={chartType === 'scatter' ? '#0284c7' : '#059669'}
                  stroke="#ffffff"
                  strokeWidth={1.5}
                />
              )}

              {idx % Math.ceil(displayPoints.length / 8) === 0 && (
                <text
                  x={cx}
                  y={height - 16}
                  textAnchor="middle"
                  className="fill-slate-500 text-[10px]"
                >
                  {p.label.slice(0, 12)}
                </text>
              )}
            </g>
          );
        })}
      </svg>

      {hoveredIdx !== null && displayPoints[hoveredIdx] && (
        <div className="mt-2 flex items-center justify-between text-xs px-3 py-1.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
          <span className="font-medium text-slate-700 dark:text-slate-300">
            {displayPoints[hoveredIdx].label}
          </span>
          <span className="font-mono font-semibold text-emerald-700 dark:text-emerald-300 tabular-nums">
            {displayPoints[hoveredIdx].value.toLocaleString()}
          </span>
        </div>
      )}
    </div>
  );
};
