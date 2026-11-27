import { CHART_COLORS, MONTH_NAMES } from '../config';
import type { ColorRecord, HelperKey, HelperLists } from '../types';

export const EMPTY_HELPERS: HelperLists = {
  Buyer: [],
  Customer: [],
  CTS: [],
  Tracking: [],
  Categories: [],
  'Color Origin': [],
};

export function normalizeHelpers(raw?: Partial<HelperLists>): HelperLists {
  const keys: HelperKey[] = [
    'Buyer',
    'Customer',
    'CTS',
    'Tracking',
    'Categories',
    'Color Origin',
  ];
  const result: HelperLists = { ...EMPTY_HELPERS };
  for (const key of keys) {
    const arr = Array.isArray(raw?.[key]) ? raw![key]! : [];
    const unique = Array.from(
      new Set(arr.map((v) => String(v ?? '').trim()).filter(Boolean))
    );
    result[key] = unique;
  }
  return result;
}

export function mergeRecordIntoHelpers(
  helpers: HelperLists,
  record: ColorRecord
): HelperLists {
  const keys: HelperKey[] = [
    'Buyer',
    'Customer',
    'CTS',
    'Tracking',
    'Categories',
    'Color Origin',
  ];
  let changed = false;
  const next: HelperLists = { ...helpers };
  for (const key of keys) {
    const val = String(record[key] ?? '').trim();
    if (val && !next[key].includes(val)) {
      next[key] = [...next[key], val];
      changed = true;
    }
  }
  return changed ? next : helpers;
}

export function getYear(dateStr: string): string {
  const s = String(dateStr ?? '').trim();
  return s.length >= 4 ? s.slice(0, 4) : '';
}

export function getMonth(dateStr: string): number {
  const s = String(dateStr ?? '').trim();
  const parts = s.split('-');
  if (parts.length < 2) return 0;
  const m = parseInt(parts[1], 10);
  return m >= 1 && m <= 12 ? m : 0;
}

export function formatDateDDMMYYYY(dateStr: string): string {
  const s = String(dateStr ?? '').trim();
  const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (!match) return s;
  return `${match[3]}/${match[2]}/${match[1]}`;
}

export function getTodayYYYYMMDD(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function isDevelop(r: ColorRecord): boolean {
  return r.Categories === 'Develop';
}

export function isCopy(r: ColorRecord): boolean {
  return r.Categories === 'Copy';
}

export function isOrder(r: ColorRecord): boolean {
  return isDevelop(r) && r.Tracking === 'Order';
}

export function isApprove(r: ColorRecord): boolean {
  return isDevelop(r) && r.Tracking === 'Approve';
}

export function getPieColorForTracking(tracking: string): string {
  if (tracking === 'Approve') return CHART_COLORS.C4;
  if (tracking === 'Customer Review') return CHART_COLORS.C1;
  if (tracking === 'Order') return CHART_COLORS.C5;
  if (tracking === 'Reject') return CHART_COLORS.C2;
  return CHART_COLORS.C6;
}

export function getAvailableYears(records: ColorRecord[]): string[] {
  const set = new Set<string>();
  for (const r of records) {
    const y = getYear(r.Date);
    if (y) set.add(y);
  }
  return Array.from(set).sort();
}

export function getAvailableMonthsForYears(
  records: ColorRecord[],
  selectedYears: string[]
): number[] {
  const yearSet = new Set(selectedYears);
  const monthSet = new Set<number>();
  for (const r of records) {
    if (!yearSet.has(getYear(r.Date))) continue;
    const m = getMonth(r.Date);
    if (m >= 1 && m <= 12) monthSet.add(m);
  }
  return Array.from(monthSet).sort((a, b) => a - b);
}

export interface MonthlyRatePoint {
  key: string;
  label: string;
  commercializeRate: number; // 0..1
  approveRate: number; // 0..1
  commercializePct: number; // 0..100
  approvePct: number; // 0..100
  developCount: number;
  orderCount: number;
  approveCount: number;
}

export interface MonthlyCopyDevelopPoint {
  key: string;
  label: string;
  Copy: number;
  Develop: number;
}

export interface PieStatusPoint {
  name: string;
  value: number;
  percent: number; // 0..1
  color: string;
}

export interface TopCustomerMatchPoint {
  customer: string;
  count: number;
}

export interface TopCustomerCommercialPoint {
  customer: string;
  developCount: number;
  orderCount: number;
  commercializeRate: number; // 0..1
  commercializePct: number; // 0..100
}

export interface DashboardMetrics {
  kpis: {
    totalColor: number;
    totalCopy: number;
    totalNew: number;
    ytdCommercializeRate: number; // 0..1
  };
  /** Chronological ascending (Jan, Feb, ...) */
  rateByMonthChrono: MonthlyRatePoint[];
  /** Ordered for Recharts horizontal bar based on barFirstOnTop */
  rateByMonthChart: MonthlyRatePoint[];
  /** Chronological ascending (Jan, Feb, ...) */
  copyAndDevelop: MonthlyCopyDevelopPoint[];
  /** Pie chart (Years slicer only, Categories = Develop) */
  ytdStatusPie: PieStatusPoint[];
  /** Descending by count, ties ascending by name */
  top10MatchingDesc: TopCustomerMatchPoint[];
  /** Ordered for Recharts horizontal bar based on barFirstOnTop */
  top10MatchingChart: TopCustomerMatchPoint[];
  /** Descending by Develop count, ties ascending by name */
  top10Commercial: TopCustomerCommercialPoint[];
  /** Reject rows (Years slicer only, Categories = Develop, Tracking = Reject, sorted Date asc) */
  rejectRows: ColorRecord[];
}

export function computeDashboardMetrics(
  records: ColorRecord[],
  selectedYears: string[],
  selectedMonths: number[],
  barFirstOnTop: boolean
): DashboardMetrics {
  const yearSet = new Set(selectedYears);
  const monthSet = new Set(selectedMonths);
  const filterByMonths = selectedMonths.length > 0;
  const multiYear = selectedYears.length > 1;

  // Records filtered by Years ONLY
  const yearRecords = records.filter((r) => yearSet.has(getYear(r.Date)));

  // Records filtered by Years AND Months
  const yearMonthRecords = filterByMonths
    ? yearRecords.filter((r) => monthSet.has(getMonth(r.Date)))
    : yearRecords;

  // 1. KPIs (Years only)
  let totalCopy = 0;
  let totalNew = 0;
  let ytdOrder = 0;
  for (const r of yearRecords) {
    if (isCopy(r)) totalCopy += 1;
    if (isDevelop(r)) {
      totalNew += 1;
      if (isOrder(r)) ytdOrder += 1;
    }
  }
  const totalColor = totalCopy + totalNew;
  const ytdCommercializeRate = totalNew > 0 ? ytdOrder / totalNew : 0;

  // Helper to build month bucket key & label
  const monthBucketMap = new Map<
    string,
    {
      sortKey: string;
      label: string;
      copy: number;
      develop: number;
      order: number;
      approve: number;
    }
  >();

  for (const r of yearMonthRecords) {
    const y = getYear(r.Date);
    const m = getMonth(r.Date);
    if (!y || m < 1 || m > 12) continue;
    const key = multiYear ? `${y}-${String(m).padStart(2, '0')}` : String(m).padStart(2, '0');
    const label = multiYear ? `${MONTH_NAMES[m - 1]}-${y.slice(2)}` : MONTH_NAMES[m - 1];

    let bucket = monthBucketMap.get(key);
    if (!bucket) {
      bucket = {
        sortKey: key,
        label,
        copy: 0,
        develop: 0,
        order: 0,
        approve: 0,
      };
      monthBucketMap.set(key, bucket);
    }
    if (isCopy(r)) bucket.copy += 1;
    if (isDevelop(r)) {
      bucket.develop += 1;
      if (isOrder(r)) bucket.order += 1;
      if (isApprove(r)) bucket.approve += 1;
    }
  }

  const sortedBuckets = Array.from(monthBucketMap.values()).sort((a, b) =>
    a.sortKey.localeCompare(b.sortKey)
  );

  // Chart 1: "% Successful & Approve Rate New Color" (only months with Develop > 0)
  const rateByMonthChrono: MonthlyRatePoint[] = sortedBuckets
    .filter((b) => b.develop > 0)
    .map((b) => {
      const commercializeRate = b.order / b.develop;
      const approveRate = b.approve / b.develop;
      return {
        key: b.sortKey,
        label: b.label,
        commercializeRate,
        approveRate,
        commercializePct: commercializeRate * 100,
        approvePct: approveRate * 100,
        developCount: b.develop,
        orderCount: b.order,
        approveCount: b.approve,
      };
    });

  // In Recharts layout="vertical", index 0 is TOP and last index is BOTTOM.
  // BAR_FIRST_ON_TOP = false -> first month at BOTTOM -> reverse chronological order.
  const rateByMonthChart = barFirstOnTop
    ? rateByMonthChrono
    : [...rateByMonthChrono].reverse();

  // Chart 2: "Color Panel Copy and Develop"
  const copyAndDevelop: MonthlyCopyDevelopPoint[] = sortedBuckets
    .filter((b) => b.copy > 0 || b.develop > 0)
    .map((b) => ({
      key: b.sortKey,
      label: b.label,
      Copy: b.copy,
      Develop: b.develop,
    }));

  // Chart 3: "YTD New Color Status" (Years only, Categories = Develop)
  const trackingCounts = new Map<string, number>();
  let totalDevForPie = 0;
  for (const r of yearRecords) {
    if (!isDevelop(r)) continue;
    totalDevForPie += 1;
    const trk = String(r.Tracking ?? '').trim() || '(Blank)';
    trackingCounts.set(trk, (trackingCounts.get(trk) ?? 0) + 1);
  }
  const preferredOrder = ['Approve', 'Customer Review', 'Order', 'Reject'];
  const ytdStatusPie: PieStatusPoint[] = Array.from(trackingCounts.entries())
    .sort((a, b) => {
      const ia = preferredOrder.indexOf(a[0]);
      const ib = preferredOrder.indexOf(b[0]);
      if (ia !== -1 && ib !== -1) return ia - ib;
      if (ia !== -1) return -1;
      if (ib !== -1) return 1;
      return a[0].localeCompare(b[0]);
    })
    .map(([name, value]) => ({
      name,
      value,
      percent: totalDevForPie > 0 ? value / totalDevForPie : 0,
      color: getPieColorForTracking(name),
    }));

  // Chart 4: "Top 10 Customers of Color Matching" (Years + Months, all Categories & Tracking)
  const custMatchMap = new Map<string, number>();
  for (const r of yearMonthRecords) {
    const cust = String(r.Customer ?? '').trim();
    if (!cust) continue;
    custMatchMap.set(cust, (custMatchMap.get(cust) ?? 0) + 1);
  }
  const top10MatchingDesc: TopCustomerMatchPoint[] = Array.from(custMatchMap.entries())
    .map(([customer, count]) => ({ customer, count }))
    .sort((a, b) => b.count - a.count || a.customer.localeCompare(b.customer))
    .slice(0, 10);

  // BAR_FIRST_ON_TOP = false -> largest at BOTTOM -> reverse descending order for Recharts
  const top10MatchingChart = barFirstOnTop
    ? top10MatchingDesc
    : [...top10MatchingDesc].reverse();

  // Chart 5: "Top 10 Customers Commercial Rate" (Years + Months, top 10 by Develop count > 0)
  const custDevMap = new Map<string, { develop: number; order: number }>();
  for (const r of yearMonthRecords) {
    if (!isDevelop(r)) continue;
    const cust = String(r.Customer ?? '').trim();
    if (!cust) continue;
    const cur = custDevMap.get(cust) ?? { develop: 0, order: 0 };
    cur.develop += 1;
    if (isOrder(r)) cur.order += 1;
    custDevMap.set(cust, cur);
  }
  const top10Commercial: TopCustomerCommercialPoint[] = Array.from(custDevMap.entries())
    .filter(([, v]) => v.develop > 0)
    .map(([customer, v]) => {
      const rate = v.order / v.develop;
      return {
        customer,
        developCount: v.develop,
        orderCount: v.order,
        commercializeRate: rate,
        commercializePct: rate * 100,
      };
    })
    .sort((a, b) => b.developCount - a.developCount || a.customer.localeCompare(b.customer))
    .slice(0, 10);

  // Reject table (Years only, Categories = Develop and Tracking = Reject, sorted Date ascending)
  const rejectRows = yearRecords
    .filter((r) => isDevelop(r) && r.Tracking === 'Reject')
    .sort((a, b) => String(a.Date ?? '').localeCompare(String(b.Date ?? '')));

  return {
    kpis: {
      totalColor,
      totalCopy,
      totalNew,
      ytdCommercializeRate,
    },
    rateByMonthChrono,
    rateByMonthChart,
    copyAndDevelop,
    ytdStatusPie,
    top10MatchingDesc,
    top10MatchingChart,
    top10Commercial,
    rejectRows,
  };
}
