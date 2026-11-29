import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Copy,
  Download,
  Palette,
  RefreshCw,
  Sparkles,
  TrendingUp,
} from 'lucide-react';
import {
  Bar,
  BarChart,
  Cell,
  ComposedChart,
  LabelList,
  Legend,
  Line,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import {
  BAR_FIRST_ON_TOP,
  CHART_COLORS,
  ENABLE_PPTX,
  MONTH_NAMES,
  SHARED_CHART_STYLE,
} from '../config';
import type { ColorRecord, PptxSelection } from '../types';
import {
  computeDashboardMetrics,
  formatDateDDMMYYYY,
  getAvailableMonthsForYears,
  getAvailableYears,
  type PieStatusPoint,
} from '../utils/dataUtils';
import { exportDashboardPptx } from '../utils/exportPptx';
import PptxDialog from './PptxDialog';

interface DashboardTabProps {
  records: ColorRecord[];
  loading: boolean;
  refreshing: boolean;
  onRefresh: () => void;
  desktopNav?: React.ReactNode;
}

const CHART_FONT = 'var(--font-sans)';
const CHART_MONO = SHARED_CHART_STYLE.monoFontFamily;

function truncateText(text: string, maxLen: number, suffix = '…'): string {
  if (text.length <= maxLen) return text;
  if (suffix === '...') {
    return `${text.slice(0, maxLen)}...`;
  }
  return `${text.slice(0, maxLen - 1)}…`;
}

interface CustomAxisTickProps {
  x?: number;
  y?: number;
  payload?: { value: string };
  isMobile?: boolean;
}

function HorizontalCustomerTick({
  x = 0,
  y = 0,
  payload,
  isMobile = false,
}: CustomAxisTickProps) {
  const full = String(payload?.value ?? '');
  const short = isMobile ? truncateText(full, 14, '...') : truncateText(full, 18);
  return (
    <g transform={`translate(${x},${y})`}>
      <text
        x={-4}
        y={0}
        dy={4}
        textAnchor="end"
        fill={SHARED_CHART_STYLE.tickFill}
        fontSize={isMobile ? 10 : 11}
        fontFamily={CHART_FONT}
      >
        <title>{full}</title>
        {short}
      </text>
    </g>
  );
}

function RotatedCustomerTick({
  x = 0,
  y = 0,
  payload,
  isMobile = false,
}: CustomAxisTickProps) {
  const full = String(payload?.value ?? '');
  const short = isMobile ? truncateText(full, 10, '...') : truncateText(full, 16);
  return (
    <g transform={`translate(${x},${y})`}>
      <text
        x={0}
        y={0}
        dy={10}
        textAnchor="end"
        fill={SHARED_CHART_STYLE.tickFill}
        fontSize={isMobile ? 10 : 11}
        fontFamily={CHART_FONT}
        transform="rotate(-45)"
      >
        <title>{full}</title>
        {short}
      </text>
    </g>
  );
}

interface LineLabelProps {
  x?: number | string;
  y?: number | string;
  value?: number | string;
  isMobile?: boolean;
}

function CommercialRateLineLabel({ x, y, value, isMobile = false }: LineLabelProps) {
  const num = Number(value ?? 0);
  const rounded = Math.round(num);
  if (!Number.isFinite(num) || rounded <= 0) return null;
  const nx = Number(x ?? 0);
  const ny = Number(y ?? 0);
  return (
    <text
      x={nx - 8}
      y={ny + 4}
      textAnchor="end"
      fill={SHARED_CHART_STYLE.tickFill}
      fontSize={isMobile ? 10 : 11}
      fontFamily={CHART_MONO}
      fontWeight={600}
    >
      {rounded}%
    </text>
  );
}

const SHOW_ALL_PIE_CALLOUTS = true;
const SMALL_SLICE_PERCENT = 5;

let pieMeasureCtx: CanvasRenderingContext2D | null | undefined;

function measureCalloutTextWidth(
  text: string,
  fontSize: number,
  fontWeight: number,
  mono = false
): number {
  if (typeof document !== 'undefined') {
    if (pieMeasureCtx === undefined) {
      const canvas = document.createElement('canvas');
      pieMeasureCtx = canvas.getContext('2d');
    }
    if (pieMeasureCtx) {
      const family = mono
        ? 'ui-monospace, SFMono-Regular, "SF Mono", Menlo, Monaco, Consolas, monospace'
        : '-apple-system, BlinkMacSystemFont, "SF Pro Text", "Inter", "Segoe UI", Roboto, sans-serif';
      pieMeasureCtx.font = `${fontWeight} ${fontSize}px ${family}`;
      return pieMeasureCtx.measureText(text).width;
    }
  }
  return text.length * fontSize * (mono ? 0.62 : 0.56);
}

interface PieCalloutBox {
  index: number;
  name: string;
  color: string;
  pct: number;
  edgeX: number;
  edgeY: number;
  anchorX: number;
  anchorY: number;
  lineDist: number;
  rectX: number;
  rectY: number;
  boxW: number;
  boxH: number;
}

interface PieCalloutLayoutResult {
  cx: number;
  cy: number;
  radius: number;
  fontSize: number;
  compact: boolean;
  callouts: PieCalloutBox[];
}

function layoutPieCallouts(
  W: number,
  H: number,
  slices: PieStatusPoint[],
  isMobile = false
): PieCalloutLayoutResult {
  const baseFont = isMobile ? 12 : 13;
  const total = slices.reduce((sum, s) => sum + (s.value > 0 ? s.value : 0), 0);
  if (total <= 0 || W <= 0 || H <= 0) {
    return {
      cx: W / 2,
      cy: H / 2,
      radius: 0,
      fontSize: baseFont,
      compact: false,
      callouts: [],
    };
  }

  const RADIAN = Math.PI / 180;
  interface SliceInfo {
    index: number;
    name: string;
    color: string;
    pct: number;
    midAngle: number;
    cos: number;
    sin: number;
  }

  // Clockwise from 12 o'clock: startAngle = 90, endAngle = -270
  const positive: SliceInfo[] = [];
  let cursor = 90;
  slices.forEach((slice, index) => {
    const val = slice.value > 0 ? slice.value : 0;
    const sweep = (val / total) * 360;
    const midAngle = cursor - sweep / 2;
    cursor -= sweep;
    if (val <= 0) return;

    positive.push({
      index,
      name: slice.name,
      color: slice.color,
      pct: Math.round(slice.percent * 100),
      midAngle,
      cos: Math.cos(-midAngle * RADIAN),
      sin: Math.sin(-midAngle * RADIAN),
    });
  });

  const edgeMargin = 6;
  const minX = edgeMargin;
  const maxX = W - edgeMargin;
  const minY = edgeMargin;
  const maxY = H - edgeMargin;
  const boxGap = 8;
  const pieGap = 8;
  const minR = 70;

  interface FontPreset {
    fontSize: number;
    padExtra: number;
    boxH: number;
    compact: boolean;
  }

  const fontPresets: FontPreset[] = [
    { fontSize: baseFont, padExtra: 34, boxH: isMobile ? 42 : 44, compact: false },
    {
      fontSize: Math.max(11, baseFont - 1),
      padExtra: 28,
      boxH: 38,
      compact: true,
    },
    { fontSize: 11, padExtra: 24, boxH: 36, compact: true },
  ];

  type StackMode = 'normal' | 'stack-left-drop' | 'stack-mid-up';

  interface DraftBox extends SliceInfo {
    boxW: number;
    boxH: number;
    edgeX: number;
    edgeY: number;
    x: number;
    y: number;
  }

  const attemptLayout = (
    R: number,
    preset: FontPreset,
    mode: StackMode
  ): PieCalloutLayoutResult & { valid: boolean } => {
    const { fontSize, padExtra, boxH } = preset;
    const cx = W / 2;
    let cy = H / 2;
    if (mode !== 'normal') {
      cy = Math.min(maxY - R - pieGap - 4, H / 2 + 16);
    }

    const items: DraftBox[] = positive.map((p) => {
      const nameW = measureCalloutTextWidth(p.name, fontSize, 600, false);
      const pctW = measureCalloutTextWidth(`${p.pct}%`, fontSize, 500, false);
      const boxW = Math.min(
        Math.ceil(Math.max(nameW, pctW) + padExtra),
        Math.max(60, W - edgeMargin * 2)
      );
      const initDist = R + 26;
      return {
        ...p,
        boxW,
        boxH,
        edgeX: cx + R * p.cos,
        edgeY: cy + R * p.sin,
        x: cx + initDist * p.cos,
        y: cy + initDist * p.sin,
      };
    });

    // Stacking rule for crowded tops near 12 o'clock
    if (mode !== 'normal') {
      const topCrowded = items
        .filter((it) => it.sin < -0.35)
        .sort((a, b) => a.edgeX - b.edgeX);
      if (topCrowded.length >= 2) {
        if (mode === 'stack-left-drop') {
          topCrowded[0].x = minX + topCrowded[0].boxW / 2;
          topCrowded[0].y = minY + boxH / 2 + boxH + boxGap;
          for (let k = 1; k < topCrowded.length; k += 1) {
            topCrowded[k].y = minY + boxH / 2;
          }
        } else {
          topCrowded.forEach((it, idx) => {
            it.y =
              idx % 2 === 1
                ? minY + boxH / 2
                : minY + boxH / 2 + boxH + boxGap;
          });
        }
      }
    }

    const clampAndKeepOutsidePie = (it: DraftBox) => {
      const hw = it.boxW / 2;
      const hh = it.boxH / 2;
      const minCx = minX + hw;
      const maxCx = maxX - hw;
      const minCy = minY + hh;
      const maxCy = maxY - hh;

      it.x = Math.max(minCx, Math.min(maxCx, it.x));
      it.y = Math.max(minCy, Math.min(maxCy, it.y));

      const minClearR = R + pieGap;
      for (let k = 0; k < 8; k += 1) {
        const closestX = Math.max(it.x - hw, Math.min(cx, it.x + hw));
        const closestY = Math.max(it.y - hh, Math.min(cy, it.y + hh));
        const dx = closestX - cx;
        const dy = closestY - cy;
        const dist = Math.hypot(dx, dy);
        if (dist >= minClearR - 0.1) break;

        const push = minClearR - dist + 0.5;
        const nx = dist > 0.001 ? dx / dist : it.cos;
        const ny = dist > 0.001 ? dy / dist : it.sin;

        const nextX = Math.max(minCx, Math.min(maxCx, it.x + nx * push));
        const nextY = Math.max(minCy, Math.min(maxCy, it.y + ny * push));

        const movedX = Math.abs(nextX - it.x);
        const movedY = Math.abs(nextY - it.y);
        if (movedX < Math.abs(nx * push) * 0.5 && Math.abs(nx) > 0.15) {
          it.x = nextX;
          const edgeDx = Math.max(0, Math.max(cx - (it.x + hw), it.x - hw - cx));
          if (edgeDx < minClearR) {
            const reqDy = Math.sqrt(minClearR * minClearR - edgeDx * edgeDx);
            const yDir = it.y > cy ? 1 : it.y < cy ? -1 : it.sin >= 0 ? 1 : -1;
            it.y = Math.max(minCy, Math.min(maxCy, cy + yDir * (reqDy + hh + 0.5)));
          }
        } else if (movedY < Math.abs(ny * push) * 0.5 && Math.abs(ny) > 0.15) {
          it.y = nextY;
          const edgeDy = Math.max(0, Math.max(cy - (it.y + hh), it.y - hh - cy));
          if (edgeDy < minClearR) {
            const reqDx = Math.sqrt(minClearR * minClearR - edgeDy * edgeDy);
            const xDir = it.x > cx ? 1 : it.x < cx ? -1 : it.cos >= 0 ? 1 : -1;
            it.x = Math.max(minCx, Math.min(maxCx, cx + xDir * (reqDx + hw + 0.5)));
          }
        } else {
          it.x = nextX;
          it.y = nextY;
        }
      }
    };

    for (const it of items) {
      clampAndKeepOutsidePie(it);
    }

    // Up to 80 rounds resolving overlaps (rectangles grown by 8px)
    for (let iter = 0; iter < 80; iter += 1) {
      let anyOverlap = false;
      for (let i = 0; i < items.length; i += 1) {
        for (let j = i + 1; j < items.length; j += 1) {
          const a = items[i];
          const b = items[j];
          const overlapX = (a.boxW + b.boxW) / 2 + boxGap - Math.abs(a.x - b.x);
          const overlapY = (a.boxH + b.boxH) / 2 + boxGap - Math.abs(a.y - b.y);
          if (overlapX > 0 && overlapY > 0) {
            anyOverlap = true;
            let pushHorizontal: boolean;
            if (iter < 40) {
              const sameRow = Math.abs(a.y - b.y) < boxH * 0.5;
              const avgAbsCos = (Math.abs(a.cos) + Math.abs(b.cos)) / 2;
              const avgAbsSin = (Math.abs(a.sin) + Math.abs(b.sin)) / 2;
              if (sameRow && avgAbsSin > 0.45) {
                pushHorizontal = true;
              } else if (avgAbsSin > 0.65 && avgAbsSin > avgAbsCos) {
                pushHorizontal = true;
              } else if (avgAbsCos > 0.65 && avgAbsCos > avgAbsSin) {
                pushHorizontal = false;
              } else {
                pushHorizontal = overlapX <= overlapY;
              }
            } else {
              pushHorizontal = overlapX <= overlapY;
            }

            if (pushHorizontal) {
              const leftBox = a.edgeX <= b.edgeX ? a : b;
              const rightBox = leftBox === a ? b : a;
              const half = overlapX / 2 + 0.25;
              const prevL = leftBox.x;
              const prevR = rightBox.x;
              leftBox.x -= half;
              rightBox.x += half;
              clampAndKeepOutsidePie(leftBox);
              clampAndKeepOutsidePie(rightBox);
              const movedL = prevL - leftBox.x;
              const movedR = rightBox.x - prevR;
              const deficit = overlapX + 0.5 - (movedL + movedR);
              if (deficit > 0.5) {
                if (movedR < half - 0.5) {
                  leftBox.x -= deficit;
                  clampAndKeepOutsidePie(leftBox);
                } else if (movedL < half - 0.5) {
                  rightBox.x += deficit;
                  clampAndKeepOutsidePie(rightBox);
                }
              }
            } else {
              const topBox = a.edgeY <= b.edgeY ? a : b;
              const botBox = topBox === a ? b : a;
              const half = overlapY / 2 + 0.25;
              const prevT = topBox.y;
              const prevB = botBox.y;
              topBox.y -= half;
              botBox.y += half;
              clampAndKeepOutsidePie(topBox);
              clampAndKeepOutsidePie(botBox);
              const movedT = prevT - topBox.y;
              const movedB = botBox.y - prevB;
              const deficit = overlapY + 0.5 - (movedT + movedB);
              if (deficit > 0.5) {
                if (movedB < half - 0.5) {
                  topBox.y -= deficit;
                  clampAndKeepOutsidePie(topBox);
                } else if (movedT < half - 0.5) {
                  botBox.y += deficit;
                  clampAndKeepOutsidePie(botBox);
                }
              }
            }
          }
        }
      }
      if (!anyOverlap) break;
    }

    // Verify all boxes inside [6, W-6] x [6, H-6], outside pie (+8px), and zero overlap
    let valid = true;
    for (const it of items) {
      const left = it.x - it.boxW / 2;
      const right = it.x + it.boxW / 2;
      const top = it.y - it.boxH / 2;
      const bottom = it.y + it.boxH / 2;
      if (
        left < minX - 0.5 ||
        right > maxX + 0.5 ||
        top < minY - 0.5 ||
        bottom > maxY + 0.5
      ) {
        valid = false;
        break;
      }
      const closestX = Math.max(left, Math.min(cx, right));
      const closestY = Math.max(top, Math.min(cy, bottom));
      if (Math.hypot(closestX - cx, closestY - cy) - R < pieGap - 0.5) {
        valid = false;
        break;
      }
    }
    if (valid) {
      for (let i = 0; i < items.length && valid; i += 1) {
        for (let j = i + 1; j < items.length; j += 1) {
          const a = items[i];
          const b = items[j];
          const ox = (a.boxW + b.boxW) / 2 + boxGap - 0.5 - Math.abs(a.x - b.x);
          const oy = (a.boxH + b.boxH) / 2 + boxGap - 0.5 - Math.abs(a.y - b.y);
          if (ox > 0 && oy > 0) {
            valid = false;
            break;
          }
        }
      }
    }

    // Center combined bounding box of pie + callouts vertically in the chart area
    let bbTop = cy - R;
    let bbBottom = cy + R;
    for (const it of items) {
      bbTop = Math.min(bbTop, it.y - it.boxH / 2);
      bbBottom = Math.max(bbBottom, it.y + it.boxH / 2);
    }
    let shiftY = H / 2 - (bbTop + bbBottom) / 2;
    if (bbTop + shiftY < minY) shiftY = minY - bbTop;
    if (bbBottom + shiftY > maxY) shiftY = maxY - bbBottom;
    cy += shiftY;

    const callouts: PieCalloutBox[] = items.map((it) => {
      const y = it.y + shiftY;
      const edgeX = cx + R * it.cos;
      const edgeY = cy + R * it.sin;
      const rectX = it.x - it.boxW / 2;
      const rectY = y - it.boxH / 2;
      const anchorX = Math.max(rectX, Math.min(edgeX, rectX + it.boxW));
      const anchorY = Math.max(rectY, Math.min(edgeY, rectY + it.boxH));
      const lineDist = Math.hypot(anchorX - edgeX, anchorY - edgeY);

      return {
        index: it.index,
        name: it.name,
        color: it.color,
        pct: it.pct,
        edgeX,
        edgeY,
        anchorX,
        anchorY,
        lineDist,
        rectX,
        rectY,
        boxW: it.boxW,
        boxH: it.boxH,
      };
    });

    return {
      valid,
      cx,
      cy,
      radius: R,
      fontSize: preset.fontSize,
      compact: preset.compact,
      callouts,
    };
  };

  const startR = Math.max(minR, Math.floor(Math.min(W, H) / 2) - 8);
  const modes: StackMode[] = ['normal', 'stack-left-drop', 'stack-mid-up'];
  let bestFallback: PieCalloutLayoutResult | null = null;

  for (let R = startR; R >= minR; R -= 6) {
    for (const mode of modes) {
      const res = attemptLayout(R, fontPresets[0], mode);
      if (res.valid) return res;
      bestFallback = res;
    }
  }
  if ((startR - minR) % 6 !== 0) {
    for (const mode of modes) {
      const res = attemptLayout(minR, fontPresets[0], mode);
      if (res.valid) return res;
      bestFallback = res;
    }
  }

  // Last resort at R = 70px: reduce font (min 11px) and shrink box padding
  for (let p = 1; p < fontPresets.length; p += 1) {
    for (const mode of modes) {
      const res = attemptLayout(minR, fontPresets[p], mode);
      if (res.valid) return res;
      bestFallback = res;
    }
  }

  // Absolute no-overlap guarantee on ultra-narrow viewports
  for (let R = minR - 6; R >= 40; R -= 6) {
    for (const mode of modes) {
      const res = attemptLayout(R, fontPresets[fontPresets.length - 1], mode);
      if (res.valid) return res;
      bestFallback = res;
    }
  }

  return (
    bestFallback ?? {
      cx: W / 2,
      cy: H / 2,
      radius: minR,
      fontSize: baseFont,
      compact: false,
      callouts: [],
    }
  );
}

function getPieDotClass(tracking: string): string {
  if (tracking === 'Approve') return 'pie-dot pie-dot-approve';
  if (tracking === 'Customer Review') return 'pie-dot pie-dot-review';
  if (tracking === 'Order') return 'pie-dot pie-dot-order';
  if (tracking === 'Reject') return 'pie-dot pie-dot-reject';
  return 'pie-dot pie-dot-other';
}

interface PieLabelInput {
  cx?: number;
  cy?: number;
  midAngle?: number;
  outerRadius?: number;
  percent?: number;
  name?: string;
  index?: number;
}

function createPieLabelRenderer(slices: PieStatusPoint[], isMobile: boolean) {
  const total = slices.reduce((sum, s) => sum + s.value, 0);
  const sliceAngles: Array<{ index: number; midAngle: number; percent: number }> = [];
  let cursor = 0;
  slices.forEach((s, i) => {
    const sweep = total > 0 ? (s.value / total) * 360 : 0;
    sliceAngles.push({
      index: i,
      midAngle: cursor + sweep / 2,
      percent: s.percent,
    });
    cursor += sweep;
  });

  return function renderPieLabelBox(props: PieLabelInput) {
    const rawPct = (props.percent ?? 0) * 100;
    if (rawPct < SMALL_SLICE_PERCENT) return null;

    const cx = props.cx ?? 0;
    const cy = props.cy ?? 0;
    const midAngle = props.midAngle ?? 0;
    const outerRadius = props.outerRadius ?? 54;
    const pct = Math.round(rawPct);
    const name = props.name ?? '';
    const sliceIndex = props.index ?? -1;

    const RADIAN = Math.PI / 180;
    const cos = Math.cos(-midAngle * RADIAN);
    const sin = Math.sin(-midAngle * RADIAN);
    const isRight = cos >= 0;

    const fontSize = isMobile ? 10 : 12;
    const boxW = isMobile
      ? Math.max(54, Math.round(name.length * 5.6 + 12))
      : Math.max(64, Math.round(name.length * 6.5 + 14));
    const boxH = isMobile ? 28 : 34;
    const radialOffset = isMobile ? 8 : 12;
    const armLen = isMobile ? 4 : 6;

    // Prevent vertical overlap among visible labels on the same side
    const sameSide = sliceAngles
      .filter((item) => {
        if (item.percent * 100 < SMALL_SLICE_PERCENT) return false;
        const itemCos = Math.cos(-item.midAngle * RADIAN);
        return (itemCos >= 0) === isRight;
      })
      .map((item) => ({
        index: item.index,
        y: cy + (outerRadius + radialOffset) * Math.sin(-item.midAngle * RADIAN),
      }))
      .sort((a, b) => a.y - b.y);

    const minGap = boxH + (isMobile ? 4 : 6);
    for (let i = 1; i < sameSide.length; i += 1) {
      if (sameSide[i].y - sameSide[i - 1].y < minGap) {
        sameSide[i].y = sameSide[i - 1].y + minGap;
      }
    }

    const placed = sameSide.find((item) => item.index === sliceIndex);
    const sx = cx + outerRadius * cos;
    const sy = cy + outerRadius * sin;
    const mx = cx + (outerRadius + radialOffset) * cos;
    const my = placed ? placed.y : cy + (outerRadius + radialOffset) * sin;
    const ex = mx + (isRight ? armLen : -armLen);
    const ey = my;

    const rectX = isRight ? ex + 2 : ex - boxW - 2;
    const rectY = ey - boxH / 2;

    return (
      <g>
        <polyline
          points={`${sx},${sy} ${mx},${my} ${ex},${ey}`}
          fill="none"
          stroke="rgba(0, 0, 0, 0.18)"
          strokeWidth={1}
        />
        <rect
          x={rectX}
          y={rectY}
          width={boxW}
          height={boxH}
          rx={8}
          fill="rgba(255, 255, 255, 0.96)"
          stroke="rgba(0, 0, 0, 0.08)"
          strokeWidth={1}
        />
        <text
          x={rectX + boxW / 2}
          y={rectY + (isMobile ? 11 : 14)}
          textAnchor="middle"
          fill={SHARED_CHART_STYLE.tickFill}
          fontSize={fontSize}
          fontWeight={600}
          fontFamily={CHART_FONT}
        >
          {name}
        </text>
        <text
          x={rectX + boxW / 2}
          y={rectY + (isMobile ? 23 : 28)}
          textAnchor="middle"
          fill={SHARED_CHART_STYLE.tickFill}
          fontSize={fontSize}
          fontWeight={700}
          fontFamily={CHART_MONO}
        >
          {pct}%
        </text>
      </g>
    );
  };
}

export default function DashboardTab({
  records,
  loading,
  refreshing,
  onRefresh,
  desktopNav,
}: DashboardTabProps) {
  const availableYears = useMemo(() => getAvailableYears(records), [records]);

  const [userSelectedYears, setUserSelectedYears] = useState<string[] | null>(null);
  const [selectedMonths, setSelectedMonths] = useState<number[]>([]);
  const [pptxOpen, setPptxOpen] = useState(false);
  const [isMobile, setIsMobile] = useState<boolean>(() =>
    typeof window !== 'undefined'
      ? window.matchMedia('(max-width: 767px)').matches
      : false
  );
  const pieWrapperRef = useRef<HTMLDivElement | null>(null);
  const [pieBoxSize, setPieBoxSize] = useState<{ width: number; height: number }>({
    width: 0,
    height: 0,
  });

  useEffect(() => {
    const mq = window.matchMedia('(max-width: 767px)');
    const onChange = (e: MediaQueryListEvent) => setIsMobile(e.matches);
    setIsMobile(mq.matches);
    mq.addEventListener('change', onChange);
    return () => mq.removeEventListener('change', onChange);
  }, []);

  // Default: only the latest year selected. Keep valid selection as data changes.
  const selectedYears = useMemo(() => {
    if (availableYears.length === 0) return [];
    if (userSelectedYears === null) {
      return [availableYears[availableYears.length - 1]];
    }
    const valid = userSelectedYears.filter((y) => availableYears.includes(y));
    return valid.length > 0 ? valid : [availableYears[availableYears.length - 1]];
  }, [availableYears, userSelectedYears]);

  const availableMonths = useMemo(
    () => getAvailableMonthsForYears(records, selectedYears),
    [records, selectedYears]
  );

  // Only keep selected months that still exist in selected years
  const effectiveSelectedMonths = useMemo(
    () => selectedMonths.filter((m) => availableMonths.includes(m)),
    [selectedMonths, availableMonths]
  );

  const metrics = useMemo(
    () =>
      computeDashboardMetrics(
        records,
        selectedYears,
        effectiveSelectedMonths,
        BAR_FIRST_ON_TOP
      ),
    [records, selectedYears, effectiveSelectedMonths]
  );

  useEffect(() => {
    if (!SHOW_ALL_PIE_CALLOUTS) return;
    const el = pieWrapperRef.current;
    if (!el) return;
    const updateSize = () => {
      const rect = el.getBoundingClientRect();
      const w = Math.round(rect.width);
      const h = Math.round(rect.height);
      setPieBoxSize((prev) =>
        prev.width === w && prev.height === h ? prev : { width: w, height: h }
      );
    };
    updateSize();
    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(updateSize);
    ro.observe(el);
    return () => ro.disconnect();
  }, [loading, metrics.ytdStatusPie.length]);

  const pieGlassLayout = useMemo<PieCalloutLayoutResult | null>(() => {
    if (!SHOW_ALL_PIE_CALLOUTS) return null;
    if (pieBoxSize.width <= 0 || pieBoxSize.height <= 0) return null;
    return layoutPieCallouts(
      pieBoxSize.width,
      pieBoxSize.height,
      metrics.ytdStatusPie,
      isMobile
    );
  }, [pieBoxSize, metrics.ytdStatusPie, isMobile]);

  const toggleYear = (year: string) => {
    const exists = selectedYears.includes(year);
    if (exists) {
      // At least one year must stay selected
      if (selectedYears.length <= 1) return;
      setUserSelectedYears(selectedYears.filter((y) => y !== year));
    } else {
      setUserSelectedYears([...selectedYears, year].sort());
    }
  };

  const toggleMonth = (monthNum: number) => {
    setSelectedMonths((prev) => {
      const validPrev = prev.filter((m) => availableMonths.includes(m));
      if (validPrev.includes(monthNum)) {
        return validPrev.filter((m) => m !== monthNum);
      }
      return [...validPrev, monthNum].sort((a, b) => a - b);
    });
  };

  const handlePptxDownload = async (selection: PptxSelection) => {
    await exportDashboardPptx(metrics, selectedYears, effectiveSelectedMonths, selection);
  };

  // Dynamic headroom for horizontal & vertical charts so outside-end labels never clip
  const maxRatePct = useMemo(() => {
    const vals = metrics.rateByMonthChart.flatMap((d) => [
      d.commercializePct,
      d.approvePct,
    ]);
    const maxV = vals.length > 0 ? Math.max(...vals) : 100;
    return Math.min(125, Math.max(20, Math.ceil((maxV + 18) / 10) * 10));
  }, [metrics.rateByMonthChart]);

  const maxCopyDev = useMemo(() => {
    const vals = metrics.copyAndDevelop.flatMap((d) => [d.Copy, d.Develop]);
    const maxV = vals.length > 0 ? Math.max(...vals) : 10;
    return Math.max(5, Math.ceil(maxV * 1.18));
  }, [metrics.copyAndDevelop]);

  const maxCustMatch = useMemo(() => {
    const vals = metrics.top10MatchingChart.map((d) => d.count);
    const maxV = vals.length > 0 ? Math.max(...vals) : 10;
    return Math.max(5, Math.ceil(maxV * 1.22));
  }, [metrics.top10MatchingChart]);

  const maxCommDev = useMemo(() => {
    const vals = metrics.top10Commercial.map((d) => d.developCount);
    const maxV = vals.length > 0 ? Math.max(...vals) : 10;
    return Math.max(5, Math.ceil(maxV * 1.2));
  }, [metrics.top10Commercial]);

  const maxCommRateAxis = useMemo(() => {
    const vals = metrics.top10Commercial.map((d) => d.commercializePct);
    const maxV = vals.length > 0 ? Math.max(...vals) : 100;
    return Math.min(100, Math.max(20, Math.ceil(maxV / 20) * 20));
  }, [metrics.top10Commercial]);

  if (loading) {
    return (
      <div>
        {desktopNav ? (
          <div className="dash-toolbar dash-toolbar-desktop">
            <div className="dash-toolbar-left">
              <div className="skeleton-block skel-btn-sm" />
            </div>
            <div className="dash-toolbar-center">{desktopNav}</div>
            <div className="dash-toolbar-right">
              {ENABLE_PPTX && <div className="skeleton-block skel-btn-md" />}
            </div>
          </div>
        ) : (
          <div className="dash-toolbar">
            <div className="skeleton-block skel-btn-sm" />
            {ENABLE_PPTX && <div className="skeleton-block skel-btn-md" />}
          </div>
        )}
        <div className="dashboard-grid">
          <div className="dash-left">
            {[0, 1, 2, 3].map((i) => (
              <div key={i} className="glass-card skel-kpi-card">
                <div className="skeleton-block skel-kpi-inner" />
              </div>
            ))}
          </div>
          <div className="dash-right">
            <div className="glass-card dash-chart-1 skel-tall">
              <div className="skeleton-block h-full w-full" />
            </div>
            <div className="glass-card dash-chart-2 skel-chart">
              <div className="skeleton-block h-full w-full" />
            </div>
            <div className="glass-card dash-chart-3 skel-chart">
              <div className="skeleton-block h-full w-full" />
            </div>
            <div className="dash-slicers">
              <div className="glass-card skel-slicer-sm">
                <div className="skeleton-block skel-slicer-sm-inner" />
              </div>
              <div className="glass-card skel-slicer-lg">
                <div className="skeleton-block skel-slicer-lg-inner" />
              </div>
            </div>
            <div className="glass-card dash-chart-4 skel-chart">
              <div className="skeleton-block h-full w-full" />
            </div>
            <div className="glass-card dash-chart-5 skel-chart">
              <div className="skeleton-block h-full w-full" />
            </div>
          </div>
          <div className="glass-card dash-reject skel-reject">
            <div className="skeleton-block skel-reject-inner" />
          </div>
        </div>
      </div>
    );
  }

  return (
    <div>
      {desktopNav ? (
        <div className="dash-toolbar dash-toolbar-desktop">
          <div className="dash-toolbar-left">
            <button
              type="button"
              className="btn-glass"
              onClick={onRefresh}
              disabled={refreshing}
            >
              <RefreshCw size={16} className={refreshing ? 'animate-spin' : ''} />
              <span>Refresh</span>
            </button>
          </div>
          <div className="dash-toolbar-center">{desktopNav}</div>
          <div className="dash-toolbar-right">
            {ENABLE_PPTX && (
              <button
                type="button"
                className="btn-primary"
                onClick={() => setPptxOpen(true)}
              >
                <Download size={16} />
                <span>Download PPTX</span>
              </button>
            )}
          </div>
        </div>
      ) : (
        <div className="dash-toolbar">
          <button
            type="button"
            className="btn-glass"
            onClick={onRefresh}
            disabled={refreshing}
          >
            <RefreshCw size={16} className={refreshing ? 'animate-spin' : ''} />
            <span>Refresh</span>
          </button>

          {ENABLE_PPTX && (
            <button
              type="button"
              className="btn-primary"
              onClick={() => setPptxOpen(true)}
            >
              <Download size={16} />
              <span>Download PPTX</span>
            </button>
          )}
        </div>
      )}

      <div className="dashboard-grid">
        {/* Left column (240px): 4 stacked KPI cards */}
        <div className="dash-left">
          <div className="glass-card kpi-card kpi-total">
            <div className="kpi-accent-bar" aria-hidden="true" />
            <div className="kpi-top-row">
              <div className="kpi-icon-badge">
                <Palette size={18} />
              </div>
              <div className="kpi-caption">TOTAL COLOR</div>
            </div>
            <div className="kpi-value">{metrics.kpis.totalColor}</div>
          </div>

          <div className="glass-card kpi-card kpi-copy">
            <div className="kpi-accent-bar" aria-hidden="true" />
            <div className="kpi-top-row">
              <div className="kpi-icon-badge">
                <Copy size={18} />
              </div>
              <div className="kpi-caption">TOTAL COPY COLOR</div>
            </div>
            <div className="kpi-value">{metrics.kpis.totalCopy}</div>
          </div>

          <div className="glass-card kpi-card kpi-new">
            <div className="kpi-accent-bar" aria-hidden="true" />
            <div className="kpi-top-row">
              <div className="kpi-icon-badge">
                <Sparkles size={18} />
              </div>
              <div className="kpi-caption">TOTAL NEW COLOR</div>
            </div>
            <div className="kpi-value">{metrics.kpis.totalNew}</div>
          </div>

          <div className="glass-card kpi-card kpi-rate">
            <div className="kpi-accent-bar" aria-hidden="true" />
            <div className="kpi-top-row">
              <div className="kpi-icon-badge">
                <TrendingUp size={18} />
              </div>
              <div className="kpi-caption">YTD COMMERCIALIZE RATE</div>
            </div>
            <div className="kpi-value font-mono-num">
              {Math.round(metrics.kpis.ytdCommercializeRate * 100)}%
            </div>
          </div>
        </div>

        {/* Right area (9 of 12): 5 charts + 2 slicer cards */}
        <div className="dash-right">
          {/* Chart 1: Left tall chart (spans 2 rows) */}
          <div className="glass-card dash-chart-1">
            <h3 className="chart-title">% Successful &amp; Approve Rate New Color</h3>
            <div className="chart-body-tall">
              {metrics.rateByMonthChart.length === 0 ? (
                <div className="chart-empty">No data available</div>
              ) : (
                <ResponsiveContainer
                  width="100%"
                  height={isMobile ? 360 : '100%'}
                  minHeight={isMobile ? 360 : 520}
                >
                  <BarChart
                    data={metrics.rateByMonthChart}
                    layout="vertical"
                    margin={
                      isMobile
                        ? { top: 6, right: 34, left: 2, bottom: 6 }
                        : { top: 8, right: 42, left: 4, bottom: 8 }
                    }
                    barCategoryGap="24%"
                    barGap={3}
                  >
                    <XAxis type="number" hide domain={[0, maxRatePct]} />
                    <YAxis
                      type="category"
                      dataKey="label"
                      width={isMobile ? 42 : 52}
                      tick={{
                        fill: SHARED_CHART_STYLE.tickFill,
                        fontSize: isMobile ? 10 : 12,
                        fontFamily: CHART_FONT,
                      }}
                      axisLine={false}
                      tickLine={false}
                    />
                    <Tooltip
                      cursor={{ fill: SHARED_CHART_STYLE.cursorFill }}
                      content={({ active, payload, label }) => {
                        if (!active || !payload || payload.length === 0) return null;
                        return (
                          <div className="chart-tooltip">
                            <div className="font-semibold mb-1">{label}</div>
                            {payload.map((entry) => (
                              <div key={String(entry.name)} className="font-mono-num">
                                {entry.name}: {Math.round(Number(entry.value ?? 0))}%
                              </div>
                            ))}
                          </div>
                        );
                      }}
                    />
                    <Legend
                      verticalAlign="bottom"
                      iconType={SHARED_CHART_STYLE.legendIconType}
                      iconSize={SHARED_CHART_STYLE.legendIconSize}
                      wrapperStyle={{
                        fontSize: isMobile ? '10px' : '12px',
                        fontFamily: CHART_FONT,
                        color: SHARED_CHART_STYLE.tickFill,
                        paddingTop: '8px',
                      }}
                    />
                    <Bar
                      dataKey="commercializePct"
                      name="% Commercialize Rate"
                      fill={CHART_COLORS.C1}
                      radius={[0, 5, 5, 0]}
                    >
                      <LabelList
                        dataKey="commercializePct"
                        position="right"
                        formatter={(v: unknown) => `${Math.round(Number(v ?? 0))}%`}
                        style={{
                          fill: SHARED_CHART_STYLE.tickFill,
                          fontSize: isMobile ? '10px' : '11px',
                          fontFamily: CHART_MONO,
                          fontWeight: 600,
                        }}
                      />
                    </Bar>
                    <Bar
                      dataKey="approvePct"
                      name="% Approve Rate"
                      fill={CHART_COLORS.C2}
                      radius={[0, 5, 5, 0]}
                    >
                      <LabelList
                        dataKey="approvePct"
                        position="right"
                        formatter={(v: unknown) => `${Math.round(Number(v ?? 0))}%`}
                        style={{
                          fill: SHARED_CHART_STYLE.tickFill,
                          fontSize: isMobile ? '10px' : '11px',
                          fontFamily: CHART_MONO,
                          fontWeight: 600,
                        }}
                      />
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              )}
            </div>
          </div>

          {/* Chart 2: Middle top */}
          <div className="glass-card dash-chart-2">
            <h3 className="chart-title">Color Panel Copy and Develop</h3>
            <div className="chart-body">
              {metrics.copyAndDevelop.length === 0 ? (
                <div className="chart-empty">No data available</div>
              ) : (
                <ResponsiveContainer
                  width="100%"
                  height={isMobile ? 280 : '100%'}
                  minHeight={isMobile ? 280 : 270}
                >
                  <BarChart
                    data={metrics.copyAndDevelop}
                    margin={{ top: 20, right: 10, left: 10, bottom: 4 }}
                    barGap={2}
                  >
                    <XAxis
                      dataKey="label"
                      tick={{
                        fill: SHARED_CHART_STYLE.tickFill,
                        fontSize: isMobile ? 10 : 11,
                        fontFamily: CHART_FONT,
                      }}
                      axisLine={{ stroke: SHARED_CHART_STYLE.axisLineStroke }}
                      tickLine={false}
                      interval={0}
                    />
                    <YAxis hide domain={[0, maxCopyDev]} />
                    <Tooltip
                      cursor={{ fill: SHARED_CHART_STYLE.cursorFill }}
                      content={({ active, payload, label }) => {
                        if (!active || !payload || payload.length === 0) return null;
                        return (
                          <div className="chart-tooltip">
                            <div className="font-semibold mb-1">{label}</div>
                            {payload.map((entry) => (
                              <div key={String(entry.name)} className="font-mono-num">
                                {entry.name}: {entry.value}
                              </div>
                            ))}
                          </div>
                        );
                      }}
                    />
                    <Legend
                      verticalAlign="bottom"
                      iconType={SHARED_CHART_STYLE.legendIconType}
                      iconSize={SHARED_CHART_STYLE.legendIconSize}
                      wrapperStyle={{
                        fontSize: isMobile ? '10px' : '12px',
                        fontFamily: CHART_FONT,
                        color: SHARED_CHART_STYLE.tickFill,
                        paddingTop: '6px',
                      }}
                    />
                    <Bar
                      dataKey="Copy"
                      name="Copy"
                      fill={CHART_COLORS.C1}
                      radius={SHARED_CHART_STYLE.barRadiusTop}
                    >
                      <LabelList
                        dataKey="Copy"
                        position="top"
                        style={{
                          fill: SHARED_CHART_STYLE.tickFill,
                          fontSize: isMobile ? '10px' : '11px',
                          fontFamily: CHART_MONO,
                          fontWeight: 600,
                        }}
                      />
                    </Bar>
                    <Bar
                      dataKey="Develop"
                      name="Develop"
                      fill={CHART_COLORS.C2}
                      radius={SHARED_CHART_STYLE.barRadiusTop}
                    >
                      <LabelList
                        dataKey="Develop"
                        position="top"
                        style={{
                          fill: SHARED_CHART_STYLE.tickFill,
                          fontSize: isMobile ? '10px' : '11px',
                          fontFamily: CHART_MONO,
                          fontWeight: 600,
                        }}
                      />
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              )}
            </div>
          </div>

          {/* Chart 3: Right top (Pie, Years slicer only) */}
          <div className="glass-card dash-chart-3">
            <h3 className="chart-title">YTD New Color Status</h3>
            {metrics.ytdStatusPie.length === 0 ? (
              <div className="chart-body">
                <div className="chart-empty">No data available</div>
              </div>
            ) : (
              <>
                {SHOW_ALL_PIE_CALLOUTS ? (
                  <div
                    className="pie-chart-wrapper pie-chart-wrapper-glass"
                    ref={pieWrapperRef}
                  >
                    {pieBoxSize.width > 0 &&
                      pieBoxSize.height > 0 &&
                      pieGlassLayout &&
                      pieGlassLayout.radius > 0 && (
                        <>
                          <PieChart
                            width={pieBoxSize.width}
                            height={pieBoxSize.height}
                            margin={{ top: 0, right: 0, left: 0, bottom: 0 }}
                          >
                            <Pie
                              data={metrics.ytdStatusPie}
                              dataKey="value"
                              nameKey="name"
                              cx={pieGlassLayout.cx}
                              cy={pieGlassLayout.cy}
                              innerRadius={0}
                              outerRadius={pieGlassLayout.radius}
                              startAngle={90}
                              endAngle={-270}
                              stroke="#FFFFFF"
                              strokeWidth={1.5}
                              label={false}
                              labelLine={false}
                              isAnimationActive={false}
                            >
                              {metrics.ytdStatusPie.map((slice: PieStatusPoint) => (
                                <Cell
                                  key={slice.name}
                                  fill={slice.color}
                                  stroke="#FFFFFF"
                                  strokeWidth={1.5}
                                />
                              ))}
                            </Pie>
                            <Tooltip
                              content={({ active, payload }) => {
                                if (!active || !payload || payload.length === 0) return null;
                                const item = payload[0].payload as PieStatusPoint;
                                return (
                                  <div className="chart-tooltip">
                                    <div className="font-bold">{item.name}</div>
                                    <div>
                                      Count: {item.value} ({Math.round(item.percent * 100)}%)
                                    </div>
                                  </div>
                                );
                              }}
                            />
                          </PieChart>

                          <svg
                            className="pie-callout-lines"
                            width={pieBoxSize.width}
                            height={pieBoxSize.height}
                            aria-hidden="true"
                          >
                            {pieGlassLayout.callouts.map((item) =>
                              item.lineDist >= 6 ? (
                                <g key={`line-${item.index}`}>
                                  <line
                                    x1={item.edgeX}
                                    y1={item.edgeY}
                                    x2={item.anchorX}
                                    y2={item.anchorY}
                                    stroke="#94A3B8"
                                    strokeWidth={1}
                                    strokeLinecap="round"
                                  />
                                  <circle
                                    cx={item.edgeX}
                                    cy={item.edgeY}
                                    r={2}
                                    fill="#94A3B8"
                                  />
                                </g>
                              ) : null
                            )}
                          </svg>

                          {pieGlassLayout.callouts.map((item) => (
                            <div
                              key={`callout-${item.index}`}
                              className={
                                pieGlassLayout.compact
                                  ? 'pie-callout-glass pie-callout-glass-compact'
                                  : 'pie-callout-glass'
                              }
                              style={{
                                left: `${item.rectX}px`,
                                top: `${item.rectY}px`,
                                fontSize: `${pieGlassLayout.fontSize}px`,
                              }}
                            >
                              <div className="pie-callout-glass-name-row">
                                <span
                                  className="pie-callout-glass-dot"
                                  style={{ backgroundColor: item.color }}
                                  aria-hidden="true"
                                />
                                <span className="pie-callout-glass-name">
                                  {item.name}
                                </span>
                              </div>
                              <div className="pie-callout-glass-pct">
                                {item.pct}%
                              </div>
                            </div>
                          ))}
                        </>
                      )}
                  </div>
                ) : (
                  <div className="pie-chart-wrapper">
                    <ResponsiveContainer
                      width="100%"
                      height={isMobile ? 340 : '100%'}
                      minHeight={isMobile ? 340 : 240}
                    >
                      <PieChart
                        margin={
                          isMobile
                            ? { top: 12, right: 12, left: 12, bottom: 12 }
                            : { top: 16, right: 28, left: 28, bottom: 16 }
                        }
                      >
                        <Pie
                          data={metrics.ytdStatusPie}
                          dataKey="value"
                          nameKey="name"
                          cx="50%"
                          cy="50%"
                          outerRadius={isMobile ? '46%' : '55%'}
                          labelLine={false}
                          label={createPieLabelRenderer(metrics.ytdStatusPie, isMobile)}
                          isAnimationActive={false}
                        >
                          {metrics.ytdStatusPie.map((slice: PieStatusPoint) => (
                            <Cell key={slice.name} fill={slice.color} />
                          ))}
                        </Pie>
                        <Tooltip
                          content={({ active, payload }) => {
                            if (!active || !payload || payload.length === 0) return null;
                            const item = payload[0].payload as PieStatusPoint;
                            return (
                              <div className="chart-tooltip">
                                <div className="font-bold">{item.name}</div>
                                <div>
                                  Count: {item.value} ({Math.round(item.percent * 100)}%)
                                </div>
                              </div>
                            );
                          }}
                        />
                      </PieChart>
                    </ResponsiveContainer>
                  </div>
                )}

                {!SHOW_ALL_PIE_CALLOUTS &&
                  metrics.ytdStatusPie.some(
                    (slice) => slice.percent * 100 < SMALL_SLICE_PERCENT
                  ) && (
                    <div className="pie-small-chips">
                      {metrics.ytdStatusPie
                        .filter((slice) => slice.percent * 100 < SMALL_SLICE_PERCENT)
                        .map((slice) => (
                          <div key={slice.name} className="pie-small-chip">
                            <span
                              className={getPieDotClass(slice.name)}
                              aria-hidden="true"
                            />
                            <span>
                              {slice.name} {Math.round(slice.percent * 100)}%
                            </span>
                          </div>
                        ))}
                    </div>
                  )}
              </>
            )}
          </div>

          {/* Slicers: Far right of top row (Years + Months) */}
          <div className="dash-slicers">
            <div className="glass-card">
              <h3 className="slicer-title">Years</h3>
              <div className="slicer-years-grid">
                {availableYears.map((yr) => {
                  const active = selectedYears.includes(yr);
                  return (
                    <button
                      key={yr}
                      type="button"
                      onClick={() => toggleYear(yr)}
                      className={
                        active
                          ? 'slicer-btn slicer-year-btn slicer-btn-active'
                          : 'slicer-btn slicer-year-btn'
                      }
                    >
                      {yr}
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="glass-card flex-1">
              <h3 className="slicer-title">Months</h3>
              <div className="slicer-months-grid">
                {availableMonths.map((monthNum) => {
                  const active = effectiveSelectedMonths.includes(monthNum);
                  return (
                    <button
                      key={monthNum}
                      type="button"
                      onClick={() => toggleMonth(monthNum)}
                      className={active ? 'slicer-btn slicer-btn-active' : 'slicer-btn'}
                    >
                      {MONTH_NAMES[monthNum - 1]}
                    </button>
                  );
                })}
              </div>
            </div>
          </div>

          {/* Chart 4: Middle bottom */}
          <div className="glass-card dash-chart-4">
            <h3 className="chart-title">Top 10 Customers of Color Matching</h3>
            <div className="chart-body">
              {metrics.top10MatchingChart.length === 0 ? (
                <div className="chart-empty">No data available</div>
              ) : (
                <ResponsiveContainer
                  width="100%"
                  height={isMobile ? 380 : '100%'}
                  minHeight={isMobile ? 380 : 300}
                >
                  <BarChart
                    data={metrics.top10MatchingChart}
                    layout="vertical"
                    margin={{ top: 6, right: 34, left: 6, bottom: 6 }}
                    barCategoryGap="34%"
                  >
                    <XAxis type="number" hide domain={[0, maxCustMatch]} />
                    <YAxis
                      type="category"
                      dataKey="customer"
                      width={isMobile ? 96 : 120}
                      axisLine={false}
                      tickLine={false}
                      tick={<HorizontalCustomerTick isMobile={isMobile} />}
                    />
                    <Tooltip
                      cursor={{ fill: SHARED_CHART_STYLE.cursorFill }}
                      content={({ active, payload }) => {
                        if (!active || !payload || payload.length === 0) return null;
                        const row = payload[0].payload as {
                          customer: string;
                          count: number;
                        };
                        return (
                          <div className="chart-tooltip">
                            <div className="font-semibold">{row.customer}</div>
                            <div className="font-mono-num">Records: {row.count}</div>
                          </div>
                        );
                      }}
                    />
                    <Bar dataKey="count" fill={CHART_COLORS.C1} radius={[0, 5, 5, 0]}>
                      <LabelList
                        dataKey="count"
                        position="right"
                        style={{
                          fill: SHARED_CHART_STYLE.tickFill,
                          fontSize: isMobile ? '10px' : '11px',
                          fontFamily: CHART_MONO,
                          fontWeight: 600,
                        }}
                      />
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              )}
            </div>
          </div>

          {/* Chart 5: Right bottom (Combo chart) */}
          <div className="glass-card dash-chart-5">
            <h3 className="chart-title">Top 10 Customers Commercial Rate</h3>
            <div className="chart-body">
              {metrics.top10Commercial.length === 0 ? (
                <div className="chart-empty">No data available</div>
              ) : (
                <ResponsiveContainer
                  width="100%"
                  height={isMobile ? 340 : '100%'}
                  minHeight={isMobile ? 340 : 300}
                >
                  <ComposedChart
                    data={metrics.top10Commercial}
                    margin={
                      isMobile
                        ? { top: 10, right: 6, left: 0, bottom: 56 }
                        : { top: 10, right: 12, left: 0, bottom: 72 }
                    }
                    barCategoryGap="44%"
                  >
                    <XAxis
                      dataKey="customer"
                      interval={0}
                      height={isMobile ? 60 : 74}
                      tick={<RotatedCustomerTick isMobile={isMobile} />}
                      axisLine={{ stroke: SHARED_CHART_STYLE.axisLineStroke }}
                      tickLine={false}
                    />
                    <YAxis
                      yAxisId="left"
                      domain={[0, maxCommDev]}
                      tick={{
                        fill: SHARED_CHART_STYLE.tickFill,
                        fontSize: isMobile ? 10 : 11,
                        fontFamily: CHART_MONO,
                      }}
                      axisLine={false}
                      tickLine={false}
                      width={isMobile ? 28 : 34}
                    />
                    <YAxis
                      yAxisId="right"
                      orientation="right"
                      domain={[0, maxCommRateAxis]}
                      tickFormatter={(v) => `${Math.round(Number(v))}%`}
                      tick={{
                        fill: SHARED_CHART_STYLE.tickFill,
                        fontSize: isMobile ? 10 : 11,
                        fontFamily: CHART_MONO,
                      }}
                      axisLine={false}
                      tickLine={false}
                      width={isMobile ? 36 : 42}
                    />
                    <Tooltip
                      cursor={{ fill: SHARED_CHART_STYLE.cursorFill }}
                      content={({ active, payload }) => {
                        if (!active || !payload || payload.length === 0) return null;
                        const row = payload[0].payload as {
                          customer: string;
                          developCount: number;
                          orderCount: number;
                          commercializePct: number;
                        };
                        return (
                          <div className="chart-tooltip">
                            <div className="font-semibold mb-1">{row.customer}</div>
                            <div className="font-mono-num">
                              Color Develop: {row.developCount}
                            </div>
                            <div className="font-mono-num">
                              % Commercialize Rate: {Math.round(row.commercializePct)}%
                            </div>
                          </div>
                        );
                      }}
                    />
                    <Legend
                      verticalAlign="top"
                      iconType={SHARED_CHART_STYLE.legendIconType}
                      iconSize={SHARED_CHART_STYLE.legendIconSize}
                      wrapperStyle={{
                        fontSize: isMobile ? '10px' : '12px',
                        fontFamily: CHART_FONT,
                        color: SHARED_CHART_STYLE.tickFill,
                        paddingBottom: '8px',
                      }}
                    />
                    <Bar
                      yAxisId="left"
                      dataKey="developCount"
                      name="Color Develop"
                      fill={CHART_COLORS.C1}
                      radius={SHARED_CHART_STYLE.barRadiusTop}
                    >
                      <LabelList
                        dataKey="developCount"
                        position="top"
                        style={{
                          fill: SHARED_CHART_STYLE.tickFill,
                          fontSize: isMobile ? '10px' : '11px',
                          fontFamily: CHART_MONO,
                          fontWeight: 600,
                        }}
                      />
                    </Bar>
                    <Line
                      yAxisId="right"
                      type="monotone"
                      dataKey="commercializePct"
                      name="% Commercialize Rate"
                      stroke={CHART_COLORS.C2}
                      strokeWidth={2}
                      dot={{ r: 4, fill: CHART_COLORS.C2, stroke: CHART_COLORS.C2 }}
                      activeDot={{ r: 5 }}
                      isAnimationActive={false}
                    >
                      <LabelList
                        dataKey="commercializePct"
                        content={<CommercialRateLineLabel isMobile={isMobile} />}
                      />
                    </Line>
                  </ComposedChart>
                </ResponsiveContainer>
              )}
            </div>
          </div>
        </div>

        {/* Reject table below the charts */}
        <div className="glass-card dash-reject">
          <div className="table-header-row">
            <div>
              <h3 className="table-title">Reject Colors</h3>
              <div className="reject-mobile-hint">Swipe sideways to see all columns</div>
            </div>
            <div className="table-count font-mono-num">
              {metrics.rejectRows.length}{' '}
              {metrics.rejectRows.length === 1 ? 'record' : 'records'}
            </div>
          </div>

          <div className="reject-table-scroll">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Date</th>
                  <th>Color name</th>
                  <th>Buyer</th>
                  <th>Customer</th>
                  <th>CTS</th>
                  <th>Tracking</th>
                  <th>Categories</th>
                  <th>Color Origin</th>
                  <th>Remark</th>
                </tr>
              </thead>
              <tbody>
                {metrics.rejectRows.length === 0 ? (
                  <tr>
                    <td colSpan={9} className="text-center py-8">
                      No record found
                    </td>
                  </tr>
                ) : (
                  metrics.rejectRows.map((rec) => (
                    <tr key={rec.ID}>
                      <td className="whitespace-nowrap font-mono-num">
                        {formatDateDDMMYYYY(rec.Date)}
                      </td>
                      <td>{rec['Color name']}</td>
                      <td>{rec.Buyer}</td>
                      <td>{rec.Customer}</td>
                      <td>{rec.CTS}</td>
                      <td>{rec.Tracking}</td>
                      <td>{rec.Categories}</td>
                      <td>{rec['Color Origin']}</td>
                      <td>{rec.Remark}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      </div>

      <PptxDialog
        isOpen={pptxOpen}
        onClose={() => setPptxOpen(false)}
        onDownload={handlePptxDownload}
      />
    </div>
  );
}
