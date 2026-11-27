import PptxGenJS from 'pptxgenjs';
import { BAR_FIRST_ON_TOP, CHART_COLORS, MONTH_NAMES } from '../config';
import type { PptxSelection } from '../types';
import {
  formatDateDDMMYYYY,
  getTodayYYYYMMDD,
  type DashboardMetrics,
} from './dataUtils';

const NAVY = '1F3A8A';
const DARK_TEXT = '0E2841';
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
    const rows = metrics.ytdStatusPie;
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

      slide.addChart(pptx.ChartType.pie, chartData, {
        x: 1.4,
        y: 0.95,
        w: 10.5,
        h: 6.1,
        chartColors: rows.map((r) => hex(r.color)),
        showLegend: false,
        showLabel: true,
        showPercent: true,
        showLeaderLines: true,
        dataLabelPosition: 'bestFit',
        dataLabelFormatCode: '0%',
        dataLabelColor: DARK_TEXT,
        dataLabelFontSize: 11,
      });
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
            dataLabelPosition: 'outEnd',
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
            dataLabelPosition: 'l',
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
