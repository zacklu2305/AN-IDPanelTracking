export const ENABLE_EXPORT_MASTERDATA = true;
export const AUTO_BAR_THICKNESS = true;
export const ALLOW_BIN_DELETE_FOREVER = false;
export const CHART_LABELS_V2 = true;
export const EXPORT_BUTTON_DIRECT_REPORT = true;
export const ENABLE_RECYCLE_BIN = true;
export const ENABLE_BULK_DELETE = true;
export const ENABLE_UNDO_TOAST = true;
export const MAX_SELECT = 200;
export const UNDO_SECONDS = 10;
export const ENABLE_UPLOAD = true;
export const MAX_UPLOAD_ROWS = 500;
export const STRICT_TRACKING_CATEGORIES = true;

export const SCRIPT_URL =
  'https://script.google.com/macros/s/AKfycbwUprxOKsnNOR7vF7i5fyMNCgdkORmm4quWXhbkIvrkFt5gV6MtyQVBcBhgErgPGy80/exec';

export const REMEMBER_SESSION = true;
export const BAR_FIRST_ON_TOP = false;
export const ENABLE_PPTX = true;
export const OPEN_ON_LAST_PAGE = true;

export const LOGO_URL =
  'https://res.cloudinary.com/dorqvdstv/image/upload/v1785116299/AN_Logo_Color_xzz9l2.png';

export const CHART_COLORS = {
  C1: '#008BC5',
  C2: '#000394',
  C3: '#A8269A',
  C4: '#005192',
  C5: '#542C97',
  C6: '#E0457A',
} as const;

export const SHARED_CHART_STYLE = {
  gridStroke: 'rgba(0,0,0,0.08)',
  gridDasharray: '3 3',
  axisLineStroke: 'rgba(0,0,0,0.12)',
  tickFill: '#1d1d1f',
  tickFontSize: 12,
  tickFontSizeCompact: 11,
  monoFontFamily: 'var(--font-mono)',
  cursorFill: 'rgba(0,34,122,0.05)',
  legendWrapperStyle: { fontSize: 12, paddingTop: 10, color: '#1d1d1f' },
  legendCompactWrapperStyle: { fontSize: 12, paddingTop: 6, color: '#1d1d1f' },
  legendIconType: 'circle' as const,
  legendIconSize: 8,
  barRadiusTop: [5, 5, 0, 0] as [number, number, number, number],
  barRadiusFlat: [0, 0, 0, 0] as [number, number, number, number],
  topLabelStyle: {
    fill: '#1d1d1f',
    fontSize: 11,
    fontFamily: 'var(--font-mono)',
    fontWeight: 600,
  },
  chart1: {
    heightClass: 'h-[340px]',
    barCategoryGap: '20%',
    barGap: 3,
    maxBarSize: 38,
  },
  chart2: {
    heightClass: 'h-[360px]',
    barCategoryGap: '24%',
    maxBarSize: 48,
  },
  chart3: {
    heightClass: 'h-[360px]',
    barCategoryGap: '24%',
    maxBarSize: 48,
  },
} as const;

export const CHART_SERIES_PALETTE = [
  '#005192',
  '#E0457A',
  '#542C97',
  '#008BC5',
  '#A8269A',
  '#000394',
] as const;

export function getChartPaletteColor(index: number): string {
  const safeIndex = Math.max(0, Math.floor(index));
  const hex = CHART_SERIES_PALETTE[safeIndex % CHART_SERIES_PALETTE.length];
  if (safeIndex < CHART_SERIES_PALETTE.length) {
    return hex;
  }
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  return `rgba(${r}, ${g}, ${b}, 0.6)`;
}

export const MONTH_NAMES = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
] as const;

export const SESSION_STORAGE_KEY = 'cpt_session';
