import PptxGenJS from 'pptxgenjs';
import {
  BAR_FIRST_ON_TOP,
  CHART_COLORS,
  CHART_LABELS_V2,
  LOGO_URL,
  MONTH_NAMES,
} from '../config';
import type { PptxSelection } from '../types';
import {
  formatDateDDMMYYYY,
  getTodayYYYYMMDD,
  type DashboardMetrics,
} from './dataUtils';

export const PPTX_PIE_LABEL_CALLOUT = true;
export const ENABLE_ENTIRE_REPORT = true;

const NAVY = '1F3A8A';
const DARK_TEXT = '0E2841';
const PIE_LABEL_TEXT = '1E2A4A';
const REPORT_BLUE = '005192';
const REPORT_CARD_BORDER = 'D5DCE8';
const REPORT_MUTED_GREY = '7A869A';
const WHITE = 'FFFFFF';
const LIGHT_BORDER = 'D6E2F0';
const SOFT_ROW = 'F4F8FC';

const hex = (c: string): string => c.replace(/^#/, '');

function addSlideHeader(pptx: PptxGenJS, slide: PptxGenJS.Slide, title: string): void {
  slide.background = { color: WHITE };
  slide.addShape(pptx.ShapeType.rect, {
    x: 0,
    y: 0,
    w: 13.333,
    h: 0.72,
    fill: { color: NAVY },
    line: { color: NAVY, width: 0 },
  });
  slide.addText(title, {
    x: 0.45,
    y: 0.1,
    w: 12.4,
    h: 0.52,
    fontFace: 'Calibri',
    fontSize: 20,
    bold: true,
    color: WHITE,
    valign: 'middle',
  });
}

function buildFilterSubtitle(selectedYears: string[], selectedMonths: number[]): string {
  const yearsText = [...selectedYears].sort().join(', ');
  const monthsText =
    selectedMonths.length === 0
      ? 'All months'
      : [...selectedMonths]
          .sort((a, b) => a - b)
          .map((m) => MONTH_NAMES[m - 1])
          .join(', ');
  return `${yearsText} | ${monthsText}`;
}

export async function exportDashboardPptx(
  metrics: DashboardMetrics,
  selectedYears: string[],
  selectedMonths: number[],
  selection: PptxSelection
): Promise<void> {
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.author = 'Zack Lu';
  pptx.title = 'Indonesia Color Panel Tracking';

  const subtitle = buildFilterSubtitle(selectedYears, selectedMonths);

  // Slide 1: Cover + 4 KPIs
  const slide1 = pptx.addSlide();
  addSlideHeader(pptx, slide1, 'Indonesia Color Panel Tracking');

  slide1.addText(subtitle, {
    x: 0.6,
    y: 1.05,
    w: 12.1,
    h: 0.45,
    fontFace: 'Calibri',
    fontSize: 16,
    color: DARK_TEXT,
    bold: false,
  });

  const kpiCards = [
    { label: 'TOTAL COLOR', value: String(metrics.kpis.totalColor) },
    { label: 'TOTAL COPY COLOR', value: String(metrics.kpis.totalCopy) },
    { label: 'TOTAL NEW COLOR', value: String(metrics.kpis.totalNew) },
    {
      label: 'YTD COMMERCIALIZE RATE',
      value: `${Math.round(metrics.kpis.ytdCommercializeRate * 100)}%`,
    },
  ];

  const cardW = 2.8;
  const cardGap = 0.31;
  const startX = 0.6;
  const cardY = 2.2;
  const cardH = 2.4;

  kpiCards.forEach((kpi, idx) => {
    const x = startX + idx * (cardW + cardGap);
    slide1.addShape(pptx.ShapeType.roundRect, {
      x,
      y: cardY,
      w: cardW,
      h: cardH,
      rectRadius: 0.12,
      fill: { color: SOFT_ROW },
      line: { color: LIGHT_BORDER, width: 1.2 },
    });
    slide1.addText(kpi.label, {
      x: x + 0.12,
      y: cardY + 0.35,
      w: cardW - 0.24,
      h: 0.55,
      fontFace: 'Calibri',
      fontSize: 12,
      bold: true,
      color: DARK_TEXT,
      align: 'center',
      valign: 'middle',
    });
    slide1.addText(kpi.value, {
      x: x + 0.12,
      y: cardY + 1.0,
      w: cardW - 0.24,
      h: 1.0,
      fontFace: 'Calibri',
      fontSize: 40,
      bold: true,
      color: NAVY,
      align: 'center',
      valign: 'middle',
    });
  });

  // Chart 1: "% Successful & Approve Rate New Color"
  if (selection.rateByMonth) {
    const slide = pptx.addSlide();
    addSlideHeader(pptx, slide, '% Successful & Approve Rate New Color');
    // PowerPoint horizontal bar puts index 0 at the bottom by default.
    const rows = BAR_FIRST_ON_TOP
      ? [...metrics.rateByMonthChrono].reverse()
      : metrics.rateByMonthChrono;

    if (rows.length === 0) {
      slide.addText('No data available for the selected filters.', {
        x: 0.6,
        y: 3.0,
        w: 12.1,
        h: 0.6,
        fontFace: 'Calibri',
        fontSize: 16,
        color: DARK_TEXT,
        align: 'center',
      });
    } else {
      const labels = rows.map((r) => r.label);
      const chartData = [
        {
          name: '% Commercialize Rate',
          labels,
          values: rows.map((r) => Number(r.commercializeRate.toFixed(4))),
        },
        {
          name: '% Approve Rate',
          labels,
          values: rows.map((r) => Number(r.approveRate.toFixed(4))),
        },
      ];

      slide.addChart(pptx.ChartType.bar, chartData, {
        x: 0.5,
        y: 0.95,
        w: 12.3,
        h: 6.1,
        barDir: 'bar',
        barGrouping: 'clustered',
        barGapWidthPct: 50,
        chartColors: [hex(CHART_COLORS.C1), hex(CHART_COLORS.C2)],
        showLegend: true,
        legendPos: 'b',
        legendFontSize: 11,
        legendColor: DARK_TEXT,
        showValue: true,
        dataLabelPosition: 'outEnd',
        dataLabelFormatCode: '0%',
        dataLabelColor: DARK_TEXT,
        dataLabelFontSize: 10,
        valAxisHidden: true,
        catAxisLabelColor: DARK_TEXT,
        catAxisLabelFontSize: 11,
        catGridLine: { style: 'none' },
        valGridLine: { style: 'none' },
      });
    }
  }

  // Chart 2: "Color Panel Copy and Develop"
  if (selection.copyAndDevelop) {
    const slide = pptx.addSlide();
    addSlideHeader(pptx, slide, 'Color Panel Copy and Develop');
    const rows = metrics.copyAndDevelop;
    if (rows.length === 0) {
      slide.addText('No data available for the selected filters.', {
        x: 0.6,
        y: 3.0,
        w: 12.1,
        h: 0.6,
        fontFace: 'Calibri',
        fontSize: 16,
        color: DARK_TEXT,
        align: 'center',
      });
    } else {
      const labels = rows.map((r) => r.label);
      const chartData = [
        { name: 'Copy', labels, values: rows.map((r) => r.Copy) },
        { name: 'Develop', labels, values: rows.map((r) => r.Develop) },
      ];

      slide.addChart(pptx.ChartType.bar, chartData, {
        x: 0.5,
        y: 0.95,
        w: 12.3,
        h: 6.1,
        barDir: 'col',
        barGrouping: 'clustered',
        chartColors: [hex(CHART_COLORS.C1), hex(CHART_COLORS.C2)],
        showLegend: true,
        legendPos: 'b',
        legendFontSize: 11,
        legendColor: DARK_TEXT,
        showValue: true,
        dataLabelPosition: 'outEnd',
        dataLabelColor: DARK_TEXT,
        dataLabelFontSize: 10,
        valAxisHidden: true,
        catAxisLabelColor: DARK_TEXT,
        catAxisLabelFontSize: 11,
        catGridLine: { style: 'none' },
        valGridLine: { style: 'none' },
      });
    }
  }

  // Chart 3: "YTD New Color Status"
  if (selection.ytdStatus) {
    const slide = pptx.addSlide();
    addSlideHeader(pptx, slide, 'YTD New Color Status');
    const rows = metrics.ytdStatusPie.filter((r) => r.value > 0);
    if (rows.length === 0) {
      slide.addText('No data available for the selected years.', {
        x: 0.6,
        y: 3.0,
        w: 12.1,
        h: 0.6,
        fontFace: 'Calibri',
        fontSize: 16,
        color: DARK_TEXT,
        align: 'center',
      });
    } else {
      const chartData = [
        {
          name: 'YTD New Color Status',
          labels: rows.map((r) => r.name),
          values: rows.map((r) => r.value),
        },
      ];
      const sliceColors = rows.map((r) => hex(r.color));

      const addPreviousNativePieChart = () => {
        slide.addChart(pptx.ChartType.pie, chartData, {
          x: 1.4,
          y: 0.95,
          w: 10.5,
          h: 6.1,
          chartColors: sliceColors,
          showLegend: false,
          showLabel: true,
          showPercent: true,
          showLeaderLines: true,
          dataLabelPosition: 'bestFit',
          dataLabelFormatCode: '0%',
          dataLabelColor: DARK_TEXT,
          dataLabelFontSize: 11,
        });
      };

      if (PPTX_PIE_LABEL_CALLOUT) {
        try {
          slide.addChart(pptx.ChartType.pie, chartData, {
            x: 1.4,
            y: 0.95,
            w: 10.5,
            h: 6.1,
            layout: { x: 0.22, y: 0.18, w: 0.56, h: 0.64 },
            firstSliceAng: 0,
            chartColors: sliceColors,
            dataBorder: { pt: 1.5, color: WHITE },
            showLegend: false,
            showLabel: true,
            showPercent: true,
            showLeaderLines: true,
            dataLabelPosition: 'outEnd',
            dataLabelFormatCode: '0%',
            dataLabelColor: PIE_LABEL_TEXT,
            dataLabelFontSize: 12,
            dataLabelFontBold: true,
          });
        } catch {
          addPreviousNativePieChart();
        }
      } else {
        addPreviousNativePieChart();
      }
    }
  }

  // Chart 4: "Top 10 Customers of Color Matching"
  if (selection.top10Matching) {
    const slide = pptx.addSlide();
    addSlideHeader(pptx, slide, 'Top 10 Customers of Color Matching');
    // PowerPoint horizontal bar puts index 0 at the bottom by default.
    // BAR_FIRST_ON_TOP = false -> largest at bottom -> descending array as-is.
    const rows = BAR_FIRST_ON_TOP
      ? [...metrics.top10MatchingDesc].reverse()
      : metrics.top10MatchingDesc;

    if (rows.length === 0) {
      slide.addText('No data available for the selected filters.', {
        x: 0.6,
        y: 3.0,
        w: 12.1,
        h: 0.6,
        fontFace: 'Calibri',
        fontSize: 16,
        color: DARK_TEXT,
        align: 'center',
      });
    } else {
      const chartData = [
        {
          name: 'Color Matching',
          labels: rows.map((r) => r.customer),
          values: rows.map((r) => r.count),
        },
      ];

      slide.addChart(pptx.ChartType.bar, chartData, {
        x: 0.5,
        y: 0.95,
        w: 12.3,
        h: 6.1,
        barDir: 'bar',
        barGrouping: 'clustered',
        barGapWidthPct: 100,
        chartColors: [hex(CHART_COLORS.C1)],
        showLegend: false,
        showValue: true,
        dataLabelPosition: 'outEnd',
        dataLabelColor: DARK_TEXT,
        dataLabelFontSize: 10,
        valAxisHidden: true,
        catAxisLabelColor: DARK_TEXT,
        catAxisLabelFontSize: 10,
        catGridLine: { style: 'none' },
        valGridLine: { style: 'none' },
      });
    }
  }

  // Chart 5: "Top 10 Customers Commercial Rate" (Native Combo: bar + line w/ secondary axis)
  if (selection.top10Commercial) {
    const slide = pptx.addSlide();
    addSlideHeader(pptx, slide, 'Top 10 Customers Commercial Rate');
    const rows = metrics.top10Commercial;
    if (rows.length === 0) {
      slide.addText('No data available for the selected filters.', {
        x: 0.6,
        y: 3.0,
        w: 12.1,
        h: 0.6,
        fontFace: 'Calibri',
        fontSize: 16,
        color: DARK_TEXT,
        align: 'center',
      });
    } else {
      const labels = rows.map((r) => r.customer);
      const comboTypes: PptxGenJS.IChartMulti[] = [
        {
          type: pptx.ChartType.bar,
          data: [
            {
              name: 'Color Develop',
              labels,
              values: rows.map((r) => r.developCount),
            },
          ],
          options: {
            chartColors: [hex(CHART_COLORS.C1)],
            barDir: 'col',
            barGrouping: 'clustered',
            barGapWidthPct: 219,
            showValue: true,
            dataLabelPosition: (CHART_LABELS_V2
              ? 'inBase'
              : 'outEnd') as PptxGenJS.IChartOpts['dataLabelPosition'],
            dataLabelColor: DARK_TEXT,
            dataLabelFontSize: 10,
            secondaryValAxis: false,
          },
        },
        {
          type: pptx.ChartType.line,
          data: [
            {
              name: '% Commercialize Rate',
              labels,
              values: rows.map((r) => Number(r.commercializeRate.toFixed(4))),
            },
          ],
          options: {
            chartColors: [hex(CHART_COLORS.C2)],
            lineDataSymbol: 'circle',
            lineDataSymbolSize: 6,
            lineSize: 2,
            showValue: true,
            dataLabelPosition: CHART_LABELS_V2 ? 't' : 'l',
            dataLabelFormatCode: '0%;-0%;""',
            dataLabelColor: DARK_TEXT,
            dataLabelFontSize: 10,
            secondaryValAxis: true,
            secondaryCatAxis: true,
          },
        },
      ];

      const comboOptions: PptxGenJS.IChartOpts = {
        x: 0.5,
        y: 0.95,
        w: 12.3,
        h: 6.1,
        showLegend: true,
        legendPos: 't',
        legendFontSize: 11,
        legendColor: DARK_TEXT,
        catAxes: [
          {
            catAxisLabelColor: DARK_TEXT,
            catAxisLabelFontSize: 9,
            catAxisLabelRotate: 45,
            catGridLine: { style: 'none' },
          },
          {
            catAxisHidden: true,
            catGridLine: { style: 'none' },
          },
        ],
        valAxes: [
          {
            valAxisLabelColor: DARK_TEXT,
            valAxisLabelFontSize: 10,
            valGridLine: { style: 'none' },
          },
          {
            valAxisLabelColor: DARK_TEXT,
            valAxisLabelFontSize: 10,
            valAxisLabelFormatCode: '0%',
            valGridLine: { style: 'none' },
          },
        ],
      };

      // Note: PptxGenJS expects options passed as 3rd arg (with undefined 2nd arg) for multi-chart
      slide.addChart(comboTypes, undefined as unknown as unknown[], comboOptions);
    }
  }

  // Reject table: native PowerPoint tables, 14 rows per slide, repeating header, "(page x/y)"
  if (selection.rejectTable) {
    const rows = metrics.rejectRows;
    const rowsPerPage = 14;
    const totalPages = Math.max(1, Math.ceil(rows.length / rowsPerPage));

    const headerCells: PptxGenJS.TableCell[] = [
      'Date',
      'Color name',
      'Buyer',
      'Customer',
      'CTS',
      'Tracking',
      'Categories',
      'Color Origin',
      'Remark',
    ].map((text) => ({
      text,
      options: {
        bold: true,
        color: WHITE,
        fill: { color: NAVY },
        fontFace: 'Calibri',
        fontSize: 9,
        align: 'left',
        valign: 'middle',
      },
    }));

    const colW = [1.0, 1.4, 1.3, 2.25, 1.1, 0.85, 0.95, 1.6, 2.08];

    for (let p = 0; p < totalPages; p++) {
      const slide = pptx.addSlide();
      addSlideHeader(pptx, slide, `Reject Colors (page ${p + 1}/${totalPages})`);

      if (rows.length === 0) {
        slide.addText('No record found', {
          x: 0.6,
          y: 3.0,
          w: 12.1,
          h: 0.6,
          fontFace: 'Calibri',
          fontSize: 16,
          color: DARK_TEXT,
          align: 'center',
        });
        continue;
      }

      const slice = rows.slice(p * rowsPerPage, (p + 1) * rowsPerPage);
      const tableRows: PptxGenJS.TableRow[] = [headerCells];

      slice.forEach((rec, idx) => {
        const fill = idx % 2 === 1 ? { color: SOFT_ROW } : { color: WHITE };
        const values = [
          formatDateDDMMYYYY(rec.Date),
          rec['Color name'] || '',
          rec.Buyer || '',
          rec.Customer || '',
          rec.CTS || '',
          rec.Tracking || '',
          rec.Categories || '',
          rec['Color Origin'] || '',
          rec.Remark || '',
        ];
        tableRows.push(
          values.map((text) => ({
            text: String(text),
            options: {
              color: DARK_TEXT,
              fill,
              fontFace: 'Calibri',
              fontSize: 8.5,
              align: 'left',
              valign: 'middle',
            },
          }))
        );
      });

      slide.addTable(tableRows, {
        x: 0.4,
        y: 0.95,
        w: 12.53,
        colW,
        border: { pt: 0.5, color: LIGHT_BORDER },
        rowH: 0.39,
        autoPage: false,
      });
    }
  }

  const yearsPart = [...selectedYears].sort().join('-') || 'all';
  const fileName = `Color_Panel_Tracking_${yearsPart}_${getTodayYYYYMMDD()}.pptx`;
  await pptx.writeFile({ fileName });
}

type KpiIconKind = 'bars' | 'bulb' | 'litBulb' | 'target';

function renderWhiteKpiIconPng(kind: KpiIconKind): string | null {
  try {
    if (typeof document === 'undefined') return null;
    const size = 192;
    const canvas = document.createElement('canvas');
    canvas.width = size;
    canvas.height = size;
    const ctx = canvas.getContext('2d');
    if (!ctx) return null;

    ctx.clearRect(0, 0, size, size);
    ctx.save();
    // Draw in 24x24 vector grid scaled to 192x192 (8x)
    ctx.scale(size / 24, size / 24);
    ctx.strokeStyle = '#FFFFFF';
    ctx.fillStyle = '#FFFFFF';
    ctx.lineWidth = 1.85;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';

    if (kind === 'bars') {
      // Three ascending rounded bars + base axis
      ctx.beginPath();
      ctx.moveTo(3, 20);
      ctx.lineTo(21, 20);
      ctx.stroke();

      const bars = [
        { x: 5, y: 12, w: 3, h: 6 },
        { x: 10.5, y: 8, w: 3, h: 10 },
        { x: 16, y: 4, w: 3, h: 14 },
      ];
      for (const b of bars) {
        ctx.beginPath();
        ctx.rect(b.x, b.y, b.w, b.h);
        ctx.fill();
      }
    } else if (kind === 'bulb' || kind === 'litBulb') {
      // Bulb glass dome
      const cy = kind === 'litBulb' ? 10.5 : 9.5;
      const r = kind === 'litBulb' ? 4.4 : 5;
      ctx.beginPath();
      ctx.arc(12, cy, r, Math.PI * 0.72, Math.PI * 0.28, false);
      ctx.lineTo(14.5, cy + r + 2.2);
      ctx.lineTo(9.5, cy + r + 2.2);
      ctx.closePath();
      ctx.stroke();

      // Screw base lines
      ctx.beginPath();
      ctx.moveTo(9.8, cy + r + 4.2);
      ctx.lineTo(14.2, cy + r + 4.2);
      ctx.moveTo(10.6, cy + r + 6.1);
      ctx.lineTo(13.4, cy + r + 6.1);
      ctx.stroke();

      if (kind === 'litBulb') {
        // Light rays around top & sides
        const rays: Array<[number, number, number, number]> = [
          [12, 2.2, 12, 4.1],
          [5.4, 5.2, 6.8, 6.4],
          [18.6, 5.2, 17.2, 6.4],
          [3.5, 10.5, 5.4, 10.5],
          [20.5, 10.5, 18.6, 10.5],
        ];
        ctx.beginPath();
        for (const [x1, y1, x2, y2] of rays) {
          ctx.moveTo(x1, y1);
          ctx.lineTo(x2, y2);
        }
        ctx.stroke();
      }
    } else if (kind === 'target') {
      // Concentric target rings + bullseye dot
      ctx.beginPath();
      ctx.arc(12, 12, 8.5, 0, Math.PI * 2);
      ctx.stroke();

      ctx.beginPath();
      ctx.arc(12, 12, 5, 0, Math.PI * 2);
      ctx.stroke();

      ctx.beginPath();
      ctx.arc(12, 12, 1.8, 0, Math.PI * 2);
      ctx.fill();
    }

    ctx.restore();
    const dataUrl = canvas.toDataURL('image/png');
    return dataUrl && dataUrl.startsWith('data:image/png;base64,') ? dataUrl : null;
  } catch {
    return null;
  }
}

async function loadLogoImage(
  url: string
): Promise<{ dataUrl: string; aspectRatio: number } | null> {
  if (typeof window === 'undefined' || typeof Image === 'undefined') return null;
  try {
    const res = await fetch(url, { mode: 'cors' });
    if (!res.ok) return null;
    const blob = await res.blob();
    const dataUrl = await new Promise<string | null>((resolve) => {
      const reader = new FileReader();
      reader.onload = () =>
        resolve(typeof reader.result === 'string' ? reader.result : null);
      reader.onerror = () => resolve(null);
      reader.readAsDataURL(blob);
    });
    if (!dataUrl || !dataUrl.includes('base64,')) return null;

    const aspectRatio = await new Promise<number | null>((resolve) => {
      const img = new Image();
      const timer = window.setTimeout(() => resolve(null), 4000);
      img.onload = () => {
        window.clearTimeout(timer);
        if (img.naturalWidth > 0 && img.naturalHeight > 0) {
          resolve(img.naturalWidth / img.naturalHeight);
        } else {
          resolve(null);
        }
      };
      img.onerror = () => {
        window.clearTimeout(timer);
        resolve(null);
      };
      img.src = dataUrl;
    });

    if (!aspectRatio || !Number.isFinite(aspectRatio) || aspectRatio <= 0) {
      return null;
    }
    return { dataUrl, aspectRatio };
  } catch {
    return null;
  }
}

interface ReportCardBox {
  x: number;
  y: number;
  w: number;
  h: number;
  title: string;
}

function drawReportCardShell(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  card: ReportCardBox
): { x: number; y: number; w: number; h: number } {
  slide.addShape(pptx.ShapeType.roundRect, {
    x: card.x,
    y: card.y,
    w: card.w,
    h: card.h,
    rectRadius: 0.08,
    fill: { color: WHITE },
    line: { color: REPORT_CARD_BORDER, width: 0.75 },
  });

  slide.addText(card.title, {
    x: card.x + 0.1,
    y: card.y + 0.05,
    w: card.w - 0.2,
    h: 0.35,
    fontFace: 'Calibri',
    fontSize: 12,
    bold: true,
    color: REPORT_BLUE,
    align: 'center',
    valign: 'middle',
  });

  return {
    x: card.x + 0.1,
    y: card.y + 0.4,
    w: card.w - 0.2,
    h: card.h - 0.5,
  };
}

function drawCardMessage(
  slide: PptxGenJS.Slide,
  box: { x: number; y: number; w: number; h: number },
  text: string
): void {
  slide.addText(text, {
    x: box.x,
    y: box.y,
    w: box.w,
    h: box.h,
    fontFace: 'Calibri',
    fontSize: 11,
    color: REPORT_MUTED_GREY,
    align: 'center',
    valign: 'middle',
  });
}

export async function exportEntireReportPptx(
  metrics: DashboardMetrics,
  selectedYears: string[]
): Promise<void> {
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.author = 'Zack Lu';
  pptx.title = 'Indonesia Color Panel Tracking Report';

  const slide = pptx.addSlide();
  slide.background = { color: WHITE };

  // 1. Header
  slide.addText('Indonesia Color Panel Tracking Report', {
    x: 0.3,
    y: 0.15,
    w: 12.7,
    h: 0.55,
    fontFace: 'Calibri',
    fontSize: 28,
    bold: true,
    color: REPORT_BLUE,
    align: 'left',
    valign: 'middle',
  });

  // 2. KPI Row (4 rounded blue cards)
  const kpiXs = [0.3, 3.53, 6.76, 9.99];
  const kpiY = 0.8;
  const kpiW = 3.03;
  const kpiH = 1.0;

  const kpiItems: Array<{ label: string; value: string; icon: KpiIconKind }> = [
    {
      label: 'TOTAL COLOR',
      value: String(metrics.kpis.totalColor),
      icon: 'bars',
    },
    {
      label: 'TOTAL COPY COLOR',
      value: String(metrics.kpis.totalCopy),
      icon: 'bulb',
    },
    {
      label: 'TOTAL NEW COLOR',
      value: String(metrics.kpis.totalNew),
      icon: 'litBulb',
    },
    {
      label: 'YTD COMMERCIALIZE RATE',
      value: `${Math.round(metrics.kpis.ytdCommercializeRate * 100)}%`,
      icon: 'target',
    },
  ];

  kpiItems.forEach((kpi, idx) => {
    const x = kpiXs[idx];
    slide.addShape(pptx.ShapeType.roundRect, {
      x,
      y: kpiY,
      w: kpiW,
      h: kpiH,
      rectRadius: 0.1,
      fill: { color: REPORT_BLUE },
      line: { color: REPORT_BLUE, width: 0 },
    });

    try {
      const iconData = renderWhiteKpiIconPng(kpi.icon);
      if (iconData) {
        slide.addImage({
          data: iconData,
          x: x + 0.25,
          y: kpiY + 0.25,
          w: 0.5,
          h: 0.5,
        });
      }
    } catch {
      // Leave icon out on failure
    }

    const textX = x + 0.82;
    const textW = kpiW - 0.92;
    slide.addText(kpi.label, {
      x: textX,
      y: kpiY + 0.13,
      w: textW,
      h: 0.3,
      fontFace: 'Calibri',
      fontSize: 11,
      bold: false,
      color: WHITE,
      align: 'center',
      valign: 'middle',
    });
    slide.addText(kpi.value, {
      x: textX,
      y: kpiY + 0.43,
      w: textW,
      h: 0.46,
      fontFace: 'Calibri',
      fontSize: 28,
      bold: true,
      color: WHITE,
      align: 'center',
      valign: 'middle',
    });
  });

  // 3. Chart Cards (3 columns x 4.11 in wide)
  // Column 1: "% Successful & Approve Rate New Color"
  const box1 = drawReportCardShell(pptx, slide, {
    x: 0.3,
    y: 2.0,
    w: 4.11,
    h: 4.95,
    title: '% Successful & Approve Rate New Color',
  });
  try {
    const rows = BAR_FIRST_ON_TOP
      ? [...metrics.rateByMonthChrono].reverse()
      : metrics.rateByMonthChrono;
    if (rows.length === 0) {
      drawCardMessage(slide, box1, 'No data');
    } else {
      const labels = rows.map((r) => r.label);
      const chartData = [
        {
          name: '% Commercialize Rate',
          labels,
          values: rows.map((r) => Number(r.commercializeRate.toFixed(4))),
        },
        {
          name: '% Approve Rate',
          labels,
          values: rows.map((r) => Number(r.approveRate.toFixed(4))),
        },
      ];
      slide.addChart(pptx.ChartType.bar, chartData, {
        x: box1.x,
        y: box1.y,
        w: box1.w,
        h: box1.h,
        barDir: 'bar',
        barGrouping: 'clustered',
        barGapWidthPct: 50,
        chartColors: [hex(CHART_COLORS.C1), hex(CHART_COLORS.C2)],
        showLegend: true,
        legendPos: 'b',
        legendFontSize: 8,
        legendColor: DARK_TEXT,
        showValue: true,
        dataLabelPosition: 'outEnd',
        dataLabelFormatCode: '0%',
        dataLabelColor: DARK_TEXT,
        dataLabelFontSize: 8,
        valAxisHidden: true,
        catAxisLabelColor: DARK_TEXT,
        catAxisLabelFontSize: 8,
        catGridLine: { style: 'none' },
        valGridLine: { style: 'none' },
      });
    }
  } catch {
    drawCardMessage(slide, box1, 'Not available');
  }

  // Column 2 top: "Color Panel Copy and Develop"
  const box2 = drawReportCardShell(pptx, slide, {
    x: 4.61,
    y: 2.0,
    w: 4.11,
    h: 2.375,
    title: 'Color Panel Copy and Develop',
  });
  try {
    const rows = metrics.copyAndDevelop;
    if (rows.length === 0) {
      drawCardMessage(slide, box2, 'No data');
    } else {
      const labels = rows.map((r) => r.label);
      const chartData = [
        { name: 'Copy', labels, values: rows.map((r) => r.Copy) },
        { name: 'Develop', labels, values: rows.map((r) => r.Develop) },
      ];
      slide.addChart(pptx.ChartType.bar, chartData, {
        x: box2.x,
        y: box2.y,
        w: box2.w,
        h: box2.h,
        barDir: 'col',
        barGrouping: 'clustered',
        chartColors: [hex(CHART_COLORS.C1), hex(CHART_COLORS.C2)],
        showLegend: true,
        legendPos: 'b',
        legendFontSize: 8,
        legendColor: DARK_TEXT,
        showValue: true,
        dataLabelPosition: 'outEnd',
        dataLabelColor: DARK_TEXT,
        dataLabelFontSize: 8,
        valAxisHidden: true,
        catAxisLabelColor: DARK_TEXT,
        catAxisLabelFontSize: 8,
        catAxisLabelRotate: rows.length > 12 ? 45 : 0,
        catGridLine: { style: 'none' },
        valGridLine: { style: 'none' },
      });
    }
  } catch {
    drawCardMessage(slide, box2, 'Not available');
  }

  // Column 2 bottom: "Top 10 Customers of Color Matching"
  const box4 = drawReportCardShell(pptx, slide, {
    x: 4.61,
    y: 4.575,
    w: 4.11,
    h: 2.375,
    title: 'Top 10 Customers of Color Matching',
  });
  try {
    const rows = BAR_FIRST_ON_TOP
      ? [...metrics.top10MatchingDesc].reverse()
      : metrics.top10MatchingDesc;
    if (rows.length === 0) {
      drawCardMessage(slide, box4, 'No data');
    } else {
      const chartData = [
        {
          name: 'Color Matching',
          labels: rows.map((r) => r.customer),
          values: rows.map((r) => r.count),
        },
      ];
      slide.addChart(pptx.ChartType.bar, chartData, {
        x: box4.x,
        y: box4.y,
        w: box4.w,
        h: box4.h,
        barDir: 'bar',
        barGrouping: 'clustered',
        barGapWidthPct: 100,
        chartColors: [hex(CHART_COLORS.C1)],
        showLegend: false,
        showValue: true,
        dataLabelPosition: 'outEnd',
        dataLabelColor: DARK_TEXT,
        dataLabelFontSize: 8,
        valAxisHidden: true,
        catAxisLabelColor: DARK_TEXT,
        catAxisLabelFontSize: 8,
        catGridLine: { style: 'none' },
        valGridLine: { style: 'none' },
      });
    }
  } catch {
    drawCardMessage(slide, box4, 'Not available');
  }

  // Column 3 top: "YTD New Color Status"
  const box3 = drawReportCardShell(pptx, slide, {
    x: 8.92,
    y: 2.0,
    w: 4.11,
    h: 2.375,
    title: 'YTD New Color Status',
  });
  try {
    const rows = metrics.ytdStatusPie.filter((r) => r.value > 0);
    if (rows.length === 0) {
      drawCardMessage(slide, box3, 'No data');
    } else {
      const chartData = [
        {
          name: 'YTD New Color Status',
          labels: rows.map((r) => r.name),
          values: rows.map((r) => r.value),
        },
      ];
      const sliceColors = rows.map((r) => hex(r.color));

      const addCompactFallbackPie = () => {
        slide.addChart(pptx.ChartType.pie, chartData, {
          x: box3.x,
          y: box3.y,
          w: box3.w,
          h: box3.h,
          chartColors: sliceColors,
          showLegend: false,
          showLabel: true,
          showPercent: true,
          showLeaderLines: true,
          dataLabelPosition: 'bestFit',
          dataLabelFormatCode: '0%',
          dataLabelColor: DARK_TEXT,
          dataLabelFontSize: 8,
        });
      };

      if (PPTX_PIE_LABEL_CALLOUT) {
        try {
          slide.addChart(pptx.ChartType.pie, chartData, {
            x: box3.x,
            y: box3.y,
            w: box3.w,
            h: box3.h,
            layout: { x: 0.22, y: 0.14, w: 0.56, h: 0.72 },
            firstSliceAng: 0,
            chartColors: sliceColors,
            dataBorder: { pt: 1.5, color: WHITE },
            showLegend: false,
            showLabel: true,
            showPercent: true,
            showLeaderLines: true,
            dataLabelPosition: 'outEnd',
            dataLabelFormatCode: '0%',
            dataLabelColor: PIE_LABEL_TEXT,
            dataLabelFontSize: 8,
            dataLabelFontBold: true,
          });
        } catch {
          addCompactFallbackPie();
        }
      } else {
        addCompactFallbackPie();
      }
    }
  } catch {
    drawCardMessage(slide, box3, 'Not available');
  }

  // Column 3 bottom: "Top 10 Customers Commercial Rate"
  const box5 = drawReportCardShell(pptx, slide, {
    x: 8.92,
    y: 4.575,
    w: 4.11,
    h: 2.375,
    title: 'Top 10 Customers Commercial Rate',
  });
  try {
    const rows = metrics.top10Commercial;
    if (rows.length === 0) {
      drawCardMessage(slide, box5, 'No data');
    } else {
      const labels = rows.map((r) => r.customer);
      const comboTypes: PptxGenJS.IChartMulti[] = [
        {
          type: pptx.ChartType.bar,
          data: [
            {
              name: 'Color Develop',
              labels,
              values: rows.map((r) => r.developCount),
            },
          ],
          options: {
            chartColors: [hex(CHART_COLORS.C1)],
            barDir: 'col',
            barGrouping: 'clustered',
            barGapWidthPct: 219,
            showValue: true,
            dataLabelPosition: (CHART_LABELS_V2
              ? 'inBase'
              : 'outEnd') as PptxGenJS.IChartOpts['dataLabelPosition'],
            dataLabelColor: DARK_TEXT,
            dataLabelFontSize: 8,
            secondaryValAxis: false,
          },
        },
        {
          type: pptx.ChartType.line,
          data: [
            {
              name: '% Commercialize Rate',
              labels,
              values: rows.map((r) => Number(r.commercializeRate.toFixed(4))),
            },
          ],
          options: {
            chartColors: [hex(CHART_COLORS.C2)],
            lineDataSymbol: 'circle',
            lineDataSymbolSize: 4,
            lineSize: 1.5,
            showValue: true,
            dataLabelPosition: CHART_LABELS_V2 ? 't' : 'l',
            dataLabelFormatCode: '0%;-0%;""',
            dataLabelColor: DARK_TEXT,
            dataLabelFontSize: 8,
            secondaryValAxis: true,
            secondaryCatAxis: true,
          },
        },
      ];

      const comboOptions: PptxGenJS.IChartOpts = {
        x: box5.x,
        y: box5.y,
        w: box5.w,
        h: box5.h,
        showLegend: true,
        legendPos: 'b',
        legendFontSize: 8,
        legendColor: DARK_TEXT,
        catAxes: [
          {
            catAxisLabelColor: DARK_TEXT,
            catAxisLabelFontSize: 7,
            catAxisLabelRotate: 45,
            catGridLine: { style: 'none' },
          },
          {
            catAxisHidden: true,
            catGridLine: { style: 'none' },
          },
        ],
        valAxes: [
          {
            valAxisLabelColor: DARK_TEXT,
            valAxisLabelFontSize: 8,
            valGridLine: { style: 'none' },
          },
          {
            valAxisLabelColor: DARK_TEXT,
            valAxisLabelFontSize: 8,
            valAxisLabelFormatCode: '0%',
            valGridLine: { style: 'none' },
          },
        ],
      };

      slide.addChart(comboTypes, undefined as unknown as unknown[], comboOptions);
    }
  } catch {
    drawCardMessage(slide, box5, 'Not available');
  }

  // 4. Footer: AkzoNobel logo at bottom right (h 0.32 in, right edge at x 13.03, y 7.05)
  try {
    const logo = await loadLogoImage(LOGO_URL);
    if (logo) {
      const logoH = 0.32;
      const logoW = logoH * logo.aspectRatio;
      slide.addImage({
        data: logo.dataUrl,
        x: 13.03 - logoW,
        y: 7.05,
        w: logoW,
        h: logoH,
        altText: 'AkzoNobel logo',
      });
    }
  } catch {
    // Leave logo out if unavailable
  }

  const yearsPart = [...selectedYears].sort().join('-') || 'all';
  const fileName = `Color_Panel_Tracking_Report_${yearsPart}_${getTodayYYYYMMDD()}.pptx`;
  await pptx.writeFile({ fileName });
}
