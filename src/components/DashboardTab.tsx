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
  AUTO_BAR_THICKNESS,
  BAR_FIRST_ON_TOP,
  CHART_COLORS,
  CHART_LABELS_V2,
  ENABLE_PPTX,
  EXPORT_BUTTON_DIRECT_REPORT,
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
import {
  exportDashboardPptx,
  exportEntireReportPptx,
} from '../utils/exportPptx';
import {
  layoutPieCallouts,
  type PieCalloutLayoutResult,
} from '../utils/pieCalloutLayout';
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

function computeAutoBarSize(
  availablePx: number,
  count: number,
  barsPerCategory: number,
  maxPx: number,
  barGapPx = 0
): number | undefined {
  if (!Number.isFinite(availablePx) || availablePx <= 0 || count <= 0) {
    return undefined;
  }
  const slot = availablePx / count;
  const target =
    barsPerCategory === 1
      ? Math.round(slot * 0.6)
      : Math.round(
          (slot * 0.78 - (barsPerCategory - 1) * barGapPx) / barsPerCategory
        );
  return Math.max(10, Math.min(maxPx, target));
}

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

interface BarLabelProps {
  x?: number | string;
  y?: number | string;
  width?: number | string;
  height?: number | string;
  value?: number | string;
}

function CommercialDevelopBarLabel({ x, y, width, height, value }: BarLabelProps) {
  const num = Number(value ?? 0);
  if (!Number.isFinite(num) || num <= 0) return null;
  const nx = Number(x ?? 0);
  const ny = Number(y ?? 0);
  const nw = Number(width ?? 0);
  const nh = Number(height ?? 0);
  const centerX = nx + nw / 2;
  const bottomY = Math.max(ny, ny + nh);
  return (
    <text
      x={centerX}
      y={bottomY - 4}
      textAnchor="middle"
      fill="#1F2937"
      fontSize={11}
      fontFamily={CHART_MONO}
      fontWeight={600}
    >
      {num}
    </text>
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
  if (CHART_LABELS_V2) {
    return (
      <text
        x={nx}
        y={ny - 10}
        textAnchor="middle"
        fill="#1F2937"
        fontSize={11}
        fontFamily={CHART_MONO}
        fontWeight={600}
      >
        {rounded}%
      </text>
    );
  }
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
  const [exportingDirect, setExportingDirect] = useState(false);
  const [exportError, setExportError] = useState('');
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
  const chart1BodyRef = useRef<HTMLDivElement | null>(null);
  const chart4BodyRef = useRef<HTMLDivElement | null>(null);
  const chart5BodyRef = useRef<HTMLDivElement | null>(null);
  const [barChartBounds, setBarChartBounds] = useState<{
    c1H: number;
    c4H: number;
    c5W: number;
  }>({ c1H: 0, c4H: 0, c5W: 0 });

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

  useEffect(() => {
    if (!AUTO_BAR_THICKNESS) return;
    try {
      const updateBounds = () => {
        const c1H = Math.round(
          chart1BodyRef.current?.getBoundingClientRect().height ?? 0
        );
        const c4H = Math.round(
          chart4BodyRef.current?.getBoundingClientRect().height ?? 0
        );
        const c5W = Math.round(
          chart5BodyRef.current?.getBoundingClientRect().width ?? 0
        );
        setBarChartBounds((prev) =>
          prev.c1H === c1H && prev.c4H === c4H && prev.c5W === c5W
            ? prev
            : { c1H, c4H, c5W }
        );
      };
      updateBounds();
      if (typeof ResizeObserver === 'undefined') return;
      const ro = new ResizeObserver(updateBounds);
      if (chart1BodyRef.current) ro.observe(chart1BodyRef.current);
      if (chart4BodyRef.current) ro.observe(chart4BodyRef.current);
      if (chart5BodyRef.current) ro.observe(chart5BodyRef.current);
      return () => ro.disconnect();
    } catch {
      return undefined;
    }
  }, [
    loading,
    isMobile,
    metrics.rateByMonthChart.length,
    metrics.top10MatchingChart.length,
    metrics.top10Commercial.length,
  ]);

  const chart1BarSize = useMemo(
    () =>
      AUTO_BAR_THICKNESS
        ? computeAutoBarSize(
            Math.max(0, barChartBounds.c1H - 50),
            metrics.rateByMonthChart.length,
            2,
            36,
            3
          )
        : undefined,
    [barChartBounds.c1H, metrics.rateByMonthChart.length]
  );

  const chart4BarSize = useMemo(
    () =>
      AUTO_BAR_THICKNESS
        ? computeAutoBarSize(
            Math.max(0, barChartBounds.c4H - 12),
            metrics.top10MatchingChart.length,
            1,
            36
          )
        : undefined,
    [barChartBounds.c4H, metrics.top10MatchingChart.length]
  );

  const chart5BarSize = useMemo(
    () =>
      AUTO_BAR_THICKNESS
        ? computeAutoBarSize(
            Math.max(0, barChartBounds.c5W - (isMobile ? 70 : 88)),
            metrics.top10Commercial.length,
            1,
            40
          )
        : undefined,
    [barChartBounds.c5W, isMobile, metrics.top10Commercial.length]
  );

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

  const handleEntireReportDownload = async () => {
    await exportEntireReportPptx(metrics, selectedYears);
  };

  const handleExportButtonClick = async () => {
    if (!EXPORT_BUTTON_DIRECT_REPORT) {
      setPptxOpen(true);
      return;
    }
    if (exportingDirect) return;
    setExportingDirect(true);
    setExportError('');
    try {
      await exportEntireReportPptx(metrics, selectedYears);
    } catch {
      setExportError('Export failed, please try again');
    } finally {
      setExportingDirect(false);
    }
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
                onClick={() => void handleExportButtonClick()}
                disabled={EXPORT_BUTTON_DIRECT_REPORT && exportingDirect}
              >
                <Download size={16} />
                <span>
                  {EXPORT_BUTTON_DIRECT_REPORT
                    ? exportingDirect
                      ? 'Exporting...'
                      : 'Export Report'
                    : 'Download PPTX'}
                </span>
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
              onClick={() => void handleExportButtonClick()}
              disabled={EXPORT_BUTTON_DIRECT_REPORT && exportingDirect}
            >
              <Download size={16} />
              <span>
                {EXPORT_BUTTON_DIRECT_REPORT
                  ? exportingDirect
                    ? 'Exporting...'
                    : 'Export Report'
                  : 'Download PPTX'}
              </span>
            </button>
          )}
        </div>
      )}

      {EXPORT_BUTTON_DIRECT_REPORT && exportError && (
        <div className="field-error text-right mb-3" role="alert">
          {exportError}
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
            <div className="chart-body-tall" ref={chart1BodyRef}>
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
                    barCategoryGap={AUTO_BAR_THICKNESS ? '11%' : '24%'}
                    barGap={3}
                    barSize={chart1BarSize}
                    maxBarSize={AUTO_BAR_THICKNESS ? 36 : undefined}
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
            <div className="chart-body" ref={chart4BodyRef}>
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
                    barCategoryGap={AUTO_BAR_THICKNESS ? '20%' : '34%'}
                    barSize={chart4BarSize}
                    maxBarSize={AUTO_BAR_THICKNESS ? 36 : undefined}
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
            <div className="chart-body" ref={chart5BodyRef}>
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
                    barCategoryGap={AUTO_BAR_THICKNESS ? '20%' : '44%'}
                    barSize={chart5BarSize}
                    maxBarSize={AUTO_BAR_THICKNESS ? 40 : undefined}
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
                      {CHART_LABELS_V2 ? (
                        <LabelList
                          dataKey="developCount"
                          content={<CommercialDevelopBarLabel />}
                        />
                      ) : (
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
                      )}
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

      {!EXPORT_BUTTON_DIRECT_REPORT && (
        <PptxDialog
          isOpen={pptxOpen}
          onClose={() => setPptxOpen(false)}
          onDownload={handlePptxDownload}
          onDownloadEntireReport={handleEntireReportDownload}
        />
      )}
    </div>
  );
}
