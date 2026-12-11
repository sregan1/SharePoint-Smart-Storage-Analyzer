import * as React from 'react';
import { Text, tokens } from '@fluentui/react-components';
import * as strings from 'SmartStorageAnalyzerWebPartStrings';
import { formatBytes } from './formatBytes';
import { formatString } from '../localeUtils';

export interface TrendPoint { t: number; value: number }

const W = 640;
const H = 200;
const PAD = { l: 64, r: 16, t: 12, b: 28 };

// One series, one axis: a line over saved scans. Marks follow the thin-mark
// rules (2px line, 8px markers with a surface ring), the grid stays recessive,
// text uses text tokens, and every point is reachable by hover AND keyboard.
// A collapsed table gives the same numbers without the picture.
export const TrendChart: React.FC<{
  points: TrendPoint[];
  metricLabel: string;
}> = ({ points, metricLabel }) => {
  const [active, setActive] = React.useState<number | null>(null);
  const svgRef = React.useRef<SVGSVGElement>(null);

  const max = Math.max(1, ...points.map((p) => p.value));
  const tMin = points[0].t;
  const tSpan = Math.max(1, points[points.length - 1].t - tMin);
  const x = (t: number): number => PAD.l + ((t - tMin) / tSpan) * (W - PAD.l - PAD.r);
  const y = (v: number): number => PAD.t + (1 - v / (max * 1.1)) * (H - PAD.t - PAD.b);
  const path = points.map((p, i) => `${i === 0 ? 'M' : 'L'}${x(p.t).toFixed(1)},${y(p.value).toFixed(1)}`).join(' ');
  const ticks = [0, 0.5, 1].map((f) => max * f);
  const dateOf = (t: number): string => new Date(t).toLocaleDateString();

  const onMove = (e: React.MouseEvent<SVGSVGElement>): void => {
    const rect = svgRef.current?.getBoundingClientRect();
    if (!rect || rect.width === 0) return;
    const px = ((e.clientX - rect.left) / rect.width) * W;
    let best = 0;
    for (let i = 1; i < points.length; i++) {
      if (Math.abs(x(points[i].t) - px) < Math.abs(x(points[best].t) - px)) best = i;
    }
    setActive(best);
  };

  const a = active != null ? points[active] : null;

  return (
    <div>
      <div style={{ minHeight: '20px', marginBottom: tokens.spacingVerticalXS }}>
        {a && (
          <Text size={200} style={{ color: tokens.colorNeutralForeground1 }}>
            {formatString(strings.Report_Trend_Point, { date: dateOf(a.t), value: formatBytes(a.value) })}
          </Text>
        )}
      </div>
      <svg
        ref={svgRef}
        viewBox={`0 0 ${W} ${H}`}
        style={{ width: '100%', height: 'auto', display: 'block', overflow: 'visible' }}
        role="img"
        aria-label={formatString(strings.Report_Trend_Aria, {
          metric: metricLabel, count: points.length, first: dateOf(points[0].t), last: dateOf(points[points.length - 1].t),
        })}
        onMouseMove={onMove}
        onMouseLeave={() => setActive(null)}
      >
        {ticks.map((v, i) => (
          <g key={i}>
            <line x1={PAD.l} x2={W - PAD.r} y1={y(v)} y2={y(v)} style={{ stroke: tokens.colorNeutralStroke2 }} strokeWidth={1} />
            <text x={PAD.l - 8} y={y(v) + 4} textAnchor="end" fontSize={11} style={{ fill: tokens.colorNeutralForeground3 }}>
              {formatBytes(v)}
            </text>
          </g>
        ))}
        <text x={PAD.l} y={H - 8} fontSize={11} textAnchor="start" style={{ fill: tokens.colorNeutralForeground3 }}>{dateOf(points[0].t)}</text>
        <text x={W - PAD.r} y={H - 8} fontSize={11} textAnchor="end" style={{ fill: tokens.colorNeutralForeground3 }}>{dateOf(points[points.length - 1].t)}</text>
        {a && (
          <line x1={x(a.t)} x2={x(a.t)} y1={PAD.t} y2={H - PAD.b} style={{ stroke: tokens.colorNeutralStroke1 }} strokeWidth={1} />
        )}
        <path d={path} fill="none" strokeWidth={2} strokeLinejoin="round" strokeLinecap="round" style={{ stroke: tokens.colorBrandForeground1 }} />
        {points.map((p, i) => (
          <circle
            key={p.t}
            cx={x(p.t)}
            cy={y(p.value)}
            r={active === i ? 5 : 4}
            strokeWidth={2}
            tabIndex={0}
            role="img"
            aria-label={formatString(strings.Report_Trend_Point, { date: dateOf(p.t), value: formatBytes(p.value) })}
            style={{ fill: tokens.colorBrandForeground1, stroke: tokens.colorNeutralBackground1, outline: 'none' }}
            onFocus={() => setActive(i)}
            onBlur={() => setActive(null)}
          />
        ))}
      </svg>
      <details style={{ marginTop: tokens.spacingVerticalXS }}>
        <summary style={{ cursor: 'pointer', fontSize: tokens.fontSizeBase200, color: tokens.colorNeutralForeground3 }}>
          {strings.Report_Trend_ShowTable}
        </summary>
        <table style={{ borderCollapse: 'collapse', fontSize: tokens.fontSizeBase200, marginTop: tokens.spacingVerticalXS }}>
          <thead>
            <tr>
              <th style={{ textAlign: 'left', paddingRight: '24px' }}>{strings.Report_Trend_Col_Date}</th>
              <th style={{ textAlign: 'right' }}>{strings.Report_Trend_Col_Value}</th>
            </tr>
          </thead>
          <tbody>
            {points.map((p) => (
              <tr key={p.t}>
                <td style={{ paddingRight: '24px' }}>{new Date(p.t).toLocaleString()}</td>
                <td style={{ textAlign: 'right' }}>{formatBytes(p.value)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </details>
    </div>
  );
};
