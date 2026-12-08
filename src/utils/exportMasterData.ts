import * as XLSX from 'xlsx';
import type { ColorRecord } from '../types';
import { getTodayYYYYMMDD } from './dataUtils';

const EXPORT_HEADERS = [
  'ID',
  'Date',
  'Color name',
  'Buyer',
  'Customer',
  'CTS',
  'Quantity (pcs)',
  'Set samples',
  'Tracking',
  'Categories',
  'Color Origin',
  'Remark',
] as const;

const EXPORT_COL_WIDTHS: XLSX.ColInfo[] = [
  { wch: 10 }, // ID
  { wch: 12 }, // Date
  { wch: 28 }, // Color name
  { wch: 18 }, // Buyer
  { wch: 32 }, // Customer
  { wch: 16 }, // CTS
  { wch: 14 }, // Quantity (pcs)
  { wch: 14 }, // Set samples
  { wch: 18 }, // Tracking
  { wch: 14 }, // Categories
  { wch: 30 }, // Color Origin
  { wch: 40 }, // Remark
];

function isValidCalendarDate(y: number, m: number, d: number): boolean {
  if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d)) {
    return false;
  }
  if (y < 1900 || y > 2999 || m < 1 || m > 12 || d < 1 || d > 31) {
    return false;
  }
  const isLeap = (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
  const daysInMonth = [31, isLeap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  return d <= daysInMonth[m - 1];
}

function toExcelDateSerial(y: number, m: number, d: number): number {
  const utc = Date.UTC(y, m - 1, d);
  const epoch = Date.UTC(1899, 11, 30);
  let serial = Math.round((utc - epoch) / 86400000);
  // Excel 1900 date system treats 1900 as a leap year (serial 60 = 1900-02-29)
  if (y === 1900 && m < 3) {
    serial -= 1;
  }
  return serial;
}

function parseDateForExport(
  raw: unknown
): { serial: number; sortMs: number } | null {
  if (raw === null || raw === undefined) return null;
  const s = String(raw).trim();
  if (!s) return null;

  let y = 0;
  let m = 0;
  let d = 0;

  const isoMatch = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$/.exec(s);
  if (isoMatch) {
    y = parseInt(isoMatch[1], 10);
    m = parseInt(isoMatch[2], 10);
    d = parseInt(isoMatch[3], 10);
  } else {
    const dmyMatch = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(s);
    if (!dmyMatch) return null;
    d = parseInt(dmyMatch[1], 10);
    m = parseInt(dmyMatch[2], 10);
    y = parseInt(dmyMatch[3], 10);
  }

  if (!isValidCalendarDate(y, m, d)) return null;
  return {
    serial: toExcelDateSerial(y, m, d),
    sortMs: Date.UTC(y, m - 1, d),
  };
}

function textCell(raw: unknown): XLSX.CellObject | undefined {
  if (raw === null || raw === undefined) return undefined;
  const s = String(raw);
  if (s === '') return undefined;
  return { t: 's', v: s };
}

function dateCell(raw: unknown): XLSX.CellObject | undefined {
  if (raw === null || raw === undefined) return undefined;
  const original = String(raw);
  if (original === '') return undefined;
  const parsed = parseDateForExport(original);
  if (parsed !== null) {
    return { t: 'n', v: parsed.serial, z: 'dd/mm/yyyy' };
  }
  return { t: 's', v: original };
}

function quantityCell(raw: unknown): XLSX.CellObject | undefined {
  if (raw === null || raw === undefined) return undefined;
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? { t: 'n', v: raw } : undefined;
  }
  const s = String(raw);
  const trimmed = s.trim();
  if (trimmed === '') return undefined;
  const num = Number(trimmed);
  if (Number.isFinite(num)) {
    return { t: 'n', v: num };
  }
  return { t: 's', v: s };
}

function applyHeaderStyleAndFreezeTopRow(rawXlsx: Uint8Array): Uint8Array {
  const cfb =
    XLSX.CFB ??
    (XLSX as unknown as { default?: { CFB?: typeof XLSX.CFB } }).default?.CFB;
  if (!cfb) return rawXlsx;

  const zip = cfb.read(rawXlsx, { type: 'array' });
  const decoder = new TextDecoder('utf-8');
  const encoder = new TextEncoder();

  const stylesEntry = cfb.find(zip, '/xl/styles.xml');
  const sheetEntry = cfb.find(zip, '/xl/worksheets/sheet1.xml');
  if (!stylesEntry || !sheetEntry) return rawXlsx;

  let stylesXml = decoder.decode(Uint8Array.from(stylesEntry.content));
  const fontsMatch = /<fonts\b([^>]*)>([\s\S]*?)<\/fonts>/.exec(stylesXml);
  const fillsMatch = /<fills\b([^>]*)>([\s\S]*?)<\/fills>/.exec(stylesXml);
  const xfsMatch = /<cellXfs\b([^>]*)>([\s\S]*?)<\/cellXfs>/.exec(stylesXml);
  if (!fontsMatch || !fillsMatch || !xfsMatch) return rawXlsx;

  const fontCountMatch = /\bcount="(\d+)"/.exec(fontsMatch[1]);
  const fillCountMatch = /\bcount="(\d+)"/.exec(fillsMatch[1]);
  const xfCountMatch = /\bcount="(\d+)"/.exec(xfsMatch[1]);
  if (!fontCountMatch || !fillCountMatch || !xfCountMatch) return rawXlsx;

  const fontCount = parseInt(fontCountMatch[1], 10);
  const fillCount = parseInt(fillCountMatch[1], 10);
  const xfCount = parseInt(xfCountMatch[1], 10);

  const boldFontXml =
    '<font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/><family val="2"/></font>';
  stylesXml = stylesXml.replace(
    /<fonts\b([^>]*)>([\s\S]*?)<\/fonts>/,
    `<fonts${fontsMatch[1].replace(/\bcount="\d+"/, `count="${fontCount + 1}"`)}>${fontsMatch[2]}${boldFontXml}</fonts>`
  );

  const greyFillXml =
    '<fill><patternFill patternType="solid"><fgColor rgb="FFE5E7EB"/><bgColor indexed="64"/></patternFill></fill>';
  stylesXml = stylesXml.replace(
    /<fills\b([^>]*)>([\s\S]*?)<\/fills>/,
    `<fills${fillsMatch[1].replace(/\bcount="\d+"/, `count="${fillCount + 1}"`)}>${fillsMatch[2]}${greyFillXml}</fills>`
  );

  const headerXfXml = `<xf numFmtId="0" fontId="${fontCount}" fillId="${fillCount}" borderId="0" xfId="0" applyFont="1" applyFill="1"/>`;
  stylesXml = stylesXml.replace(
    /<cellXfs\b([^>]*)>([\s\S]*?)<\/cellXfs>/,
    `<cellXfs${xfsMatch[1].replace(/\bcount="\d+"/, `count="${xfCount + 1}"`)}>${xfsMatch[2]}${headerXfXml}</cellXfs>`
  );

  stylesEntry.content = encoder.encode(stylesXml);
  stylesEntry.size = stylesEntry.content.length;

  let sheetXml = decoder.decode(Uint8Array.from(sheetEntry.content));
  sheetXml = sheetXml.replace(
    /<sheetView([^>]*)\/>/,
    '<sheetView$1><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView>'
  );

  sheetXml = sheetXml.replace(
    /(<row\s+r="1"[^>]*>)([\s\S]*?)(<\/row>)/,
    (_, open: string, inner: string, close: string) => {
      const styledInner = inner.replace(
        /<c\s+([^/>]+?)(\s*\/)?>/g,
        (_m: string, attrs: string, selfClose: string | undefined) => {
          const updatedAttrs = /\bs="\d+"/.test(attrs)
            ? attrs.replace(/\bs="\d+"/, `s="${xfCount}"`)
            : `${attrs} s="${xfCount}"`;
          return `<c ${updatedAttrs}${selfClose || ''}>`;
        }
      );
      return `${open}${styledInner}${close}`;
    }
  );

  sheetEntry.content = encoder.encode(sheetXml);
  sheetEntry.size = sheetEntry.content.length;

  const patched = cfb.write(zip, { type: 'array', fileType: 'zip' });
  return new Uint8Array(patched);
}

export function exportMasterDataToExcel(records: ColorRecord[]): void {
  const sorted = [...records].sort((a, b) => {
    const pa = parseDateForExport(a.Date);
    const pb = parseDateForExport(b.Date);
    const ta = pa ? pa.sortMs : Date.parse(String(a.Date ?? '')) || 0;
    const tb = pb ? pb.sortMs : Date.parse(String(b.Date ?? '')) || 0;
    if (ta !== tb) return ta - tb;
    return String(a.ID ?? '').localeCompare(String(b.ID ?? ''));
  });

  const rows: Array<Array<string | XLSX.CellObject | undefined>> = [
    [...EXPORT_HEADERS],
    ...sorted.map((rec) => [
      textCell(rec.ID),
      dateCell(rec.Date),
      textCell(rec['Color name']),
      textCell(rec.Buyer),
      textCell(rec.Customer),
      textCell(rec.CTS),
      quantityCell(rec['Quantity (pcs)']),
      textCell(rec['Set samples']),
      textCell(rec.Tracking),
      textCell(rec.Categories),
      textCell(rec['Color Origin']),
      textCell(rec.Remark),
    ]),
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = EXPORT_COL_WIDTHS;

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'MasterData');

  const rawBuffer = XLSX.write(wb, {
    type: 'array',
    bookType: 'xlsx',
  }) as ArrayBuffer;
  const finalBytes = applyHeaderStyleAndFreezeTopRow(new Uint8Array(rawBuffer));

  const blobBytes = new Uint8Array(finalBytes.length);
  blobBytes.set(finalBytes);
  const blob = new Blob([blobBytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = `MasterData_${getTodayYYYYMMDD()}.xlsx`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}
