import * as XLSX from 'xlsx';
import { MAX_UPLOAD_ROWS, STRICT_TRACKING_CATEGORIES } from '../config';
import type {
  ColorRecord,
  HelperKey,
  HelperLists,
  UploadRecordPayload,
} from '../types';

export const UPLOAD_HEADERS = [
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

export type UploadHeader = (typeof UPLOAD_HEADERS)[number];

const REQUIRED_HEADERS: UploadHeader[] = [
  'Date',
  'Color name',
  'Buyer',
  'Customer',
  'Quantity (pcs)',
  'Tracking',
  'Categories',
];

const LIST_COLUMNS: HelperKey[] = [
  'Buyer',
  'Customer',
  'CTS',
  'Tracking',
  'Categories',
  'Color Origin',
];

const WARN_UNLISTED_COLUMNS: HelperKey[] = [
  'Buyer',
  'Customer',
  'CTS',
  'Color Origin',
];

const STRICT_LIST_COLUMNS: HelperKey[] = ['Tracking', 'Categories'];

export interface UploadIssue {
  row: number;
  column: string;
  problem: string;
}

export interface UploadParseResult {
  fileName: string;
  fatalError: string | null;
  ignoredColumns: string[];
  totalRows: number;
  rows: UploadRecordPayload[];
  errors: UploadIssue[];
  warnings: UploadIssue[];
}

function cleanText(val: unknown): string {
  if (val === null || val === undefined) return '';
  return String(val).trim().replace(/\s+/g, ' ');
}

function normalizeHeader(val: unknown): string {
  return cleanText(val).toLowerCase();
}

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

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

function formatYMD(y: number, m: number, d: number): string {
  return `${String(y).padStart(4, '0')}-${pad2(m)}-${pad2(d)}`;
}

function parseExcelDateSerial(serial: number, date1904: boolean): string | null {
  if (!Number.isFinite(serial) || serial < 1) return null;
  const adjusted = date1904 ? serial + 1462 : serial;
  const parsed = XLSX.SSF.parse_date_code(adjusted);
  if (!parsed) return null;
  const { y, m, d } = parsed;
  if (!isValidCalendarDate(y, m, d)) return null;
  return formatYMD(y, m, d);
}

function parseUploadDate(raw: unknown, date1904: boolean): string | null {
  if (typeof raw === 'number') {
    return parseExcelDateSerial(raw, date1904);
  }

  if (raw instanceof Date) {
    if (Number.isNaN(raw.getTime())) return null;
    const y = raw.getUTCFullYear();
    const m = raw.getUTCMonth() + 1;
    const d = raw.getUTCDate();
    return isValidCalendarDate(y, m, d) ? formatYMD(y, m, d) : null;
  }

  const s = cleanText(raw);
  if (!s) return null;

  // yyyy-mm-dd
  const isoMatch = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s);
  if (isoMatch) {
    const y = parseInt(isoMatch[1], 10);
    const m = parseInt(isoMatch[2], 10);
    const d = parseInt(isoMatch[3], 10);
    return isValidCalendarDate(y, m, d) ? formatYMD(y, m, d) : null;
  }

  // d/m/yyyy or dd/mm/yyyy (day first)
  const slashMatch = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  if (slashMatch) {
    const d = parseInt(slashMatch[1], 10);
    const m = parseInt(slashMatch[2], 10);
    const y = parseInt(slashMatch[3], 10);
    return isValidCalendarDate(y, m, d) ? formatYMD(y, m, d) : null;
  }

  // dd-mm-yyyy (day first)
  const dashMatch = /^(\d{1,2})-(\d{1,2})-(\d{4})$/.exec(s);
  if (dashMatch) {
    const d = parseInt(dashMatch[1], 10);
    const m = parseInt(dashMatch[2], 10);
    const y = parseInt(dashMatch[3], 10);
    return isValidCalendarDate(y, m, d) ? formatYMD(y, m, d) : null;
  }

  // Numeric Excel serial passed as text
  if (/^\d{4,6}(\.\d+)?$/.test(s)) {
    return parseExcelDateSerial(Number(s), date1904);
  }

  return null;
}

function parseUploadQuantity(raw: unknown): number | null {
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }
  const s = cleanText(raw);
  if (!s) return null;
  if (!/^[+-]?(\d+([.,]\d+)?|[.,]\d+)$/.test(s)) {
    return null;
  }
  const num = Number(s.replace(',', '.'));
  return Number.isFinite(num) ? num : null;
}

export function resolveDropdownLists(
  helpers: HelperLists,
  records: ColorRecord[]
): HelperLists {
  const result = {} as HelperLists;
  for (const key of LIST_COLUMNS) {
    if (Array.isArray(helpers[key]) && helpers[key].length > 0) {
      result[key] = helpers[key];
    } else {
      const set = new Set<string>();
      for (const rec of records) {
        const val = cleanText(rec[key]);
        if (val) set.add(val);
      }
      result[key] = Array.from(set).sort((a, b) => a.localeCompare(b));
    }
  }
  return result;
}

export function downloadUploadTemplate(
  helpers: HelperLists,
  records: ColorRecord[]
): void {
  const lists = resolveDropdownLists(helpers, records);
  const wb = XLSX.utils.book_new();

  // Sheet 1: Data (row 1 headers only, no sample rows)
  const dataWs = XLSX.utils.aoa_to_sheet([[...UPLOAD_HEADERS]]);
  dataWs['!cols'] = UPLOAD_HEADERS.map((header) => {
    if (header === 'Color name') return { wch: 24 };
    if (header === 'Remark') return { wch: 40 };
    return { wch: 18 };
  });
  XLSX.utils.book_append_sheet(wb, dataWs, 'Data');

  // Sheet 2: Lists (one column per dropdown list)
  const maxListLen = LIST_COLUMNS.reduce(
    (max, key) => Math.max(max, lists[key].length),
    0
  );
  const listsAoa: string[][] = [[...LIST_COLUMNS]];
  for (let i = 0; i < maxListLen; i += 1) {
    listsAoa.push(LIST_COLUMNS.map((key) => lists[key][i] ?? ''));
  }
  const listsWs = XLSX.utils.aoa_to_sheet(listsAoa);
  listsWs['!cols'] = LIST_COLUMNS.map(() => ({ wch: 22 }));
  XLSX.utils.book_append_sheet(wb, listsWs, 'Lists');

  // Sheet 3: Guide
  const guideAoa: (string | number)[][] = [
    ['Column', 'Required', 'Accepted values / format', 'Example'],
    ['Date', 'Yes', 'yyyy-mm-dd or dd/mm/yyyy', '2026-11-28'],
    ['Color name', 'Yes', 'Text', '1686'],
    ['Buyer', 'Yes', 'See the Lists sheet', lists.Buyer[0] ?? ''],
    ['Customer', 'Yes', 'See the Lists sheet', lists.Customer[0] ?? ''],
    ['CTS', 'No', 'See the Lists sheet', lists.CTS[0] ?? ''],
    ['Quantity (pcs)', 'Yes', 'a number', 12],
    ['Set samples', 'No', 'Text', ''],
    ['Tracking', 'Yes', 'one of the Tracking list', 'Order'],
    ['Categories', 'Yes', 'Copy or Develop (see the Lists sheet)', 'Develop'],
    [
      'Color Origin',
      'No',
      'See the Lists sheet',
      lists['Color Origin'][0] ?? '',
    ],
    ['Remark', 'No', 'Text', ''],
    ['Do not rename or reorder the headers in the Data sheet.', '', '', ''],
  ];
  const guideWs = XLSX.utils.aoa_to_sheet(guideAoa);
  guideWs['!cols'] = [{ wch: 20 }, { wch: 12 }, { wch: 44 }, { wch: 20 }];
  XLSX.utils.book_append_sheet(wb, guideWs, 'Guide');

  XLSX.writeFile(wb, 'Color_Panel_Tracking_Upload_Template.xlsx');
}

export function downloadUploadErrorReport(errors: UploadIssue[]): void {
  const wb = XLSX.utils.book_new();
  const aoa: (string | number)[][] = [
    ['Row', 'Column', 'Problem'],
    ...errors.map((err) => [err.row, err.column, err.problem]),
  ];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [{ wch: 10 }, { wch: 20 }, { wch: 56 }];
  XLSX.utils.book_append_sheet(wb, ws, 'Errors');
  XLSX.writeFile(wb, 'Upload_Errors.xlsx');
}

export async function parseUploadFile(
  file: File,
  helpers: HelperLists,
  existingRecords: ColorRecord[]
): Promise<UploadParseResult> {
  const fileName = file.name;
  const lists = resolveDropdownLists(helpers, existingRecords);

  let wb: XLSX.WorkBook;
  try {
    const buffer = await file.arrayBuffer();
    wb = XLSX.read(buffer, { type: 'array', raw: true, cellDates: false });
  } catch {
    return {
      fileName,
      fatalError: 'Could not read this file. Please upload a valid .xlsx, .xls, or .csv file.',
      ignoredColumns: [],
      totalRows: 0,
      rows: [],
      errors: [],
      warnings: [],
    };
  }

  if (!wb.SheetNames || wb.SheetNames.length === 0) {
    return {
      fileName,
      fatalError: 'The file has no data rows.',
      ignoredColumns: [],
      totalRows: 0,
      rows: [],
      errors: [],
      warnings: [],
    };
  }

  const exactDataSheet = wb.SheetNames.find((name) => name === 'Data');
  const ciDataSheet = wb.SheetNames.find(
    (name) => name.trim().toLowerCase() === 'data'
  );
  const sheetName = exactDataSheet || ciDataSheet || wb.SheetNames[0];
  const sheet = wb.Sheets[sheetName];
  const date1904 = Boolean(wb.Workbook?.WBProps?.date1904);

  const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    raw: true,
    defval: '',
  });

  if (matrix.length === 0) {
    return {
      fileName,
      fatalError: 'The file has no data rows.',
      ignoredColumns: [],
      totalRows: 0,
      rows: [],
      errors: [],
      warnings: [],
    };
  }

  const rawHeaderRow = Array.isArray(matrix[0]) ? matrix[0] : [];
  const canonicalByNorm = new Map<string, UploadHeader>();
  for (const h of UPLOAD_HEADERS) {
    canonicalByNorm.set(normalizeHeader(h), h);
  }

  const headerIndex = new Map<UploadHeader, number>();
  const ignoredColumns: string[] = [];

  for (let colIdx = 0; colIdx < rawHeaderRow.length; colIdx += 1) {
    const display = cleanText(rawHeaderRow[colIdx]);
    if (!display) continue;
    const norm = display.toLowerCase();
    const matched = canonicalByNorm.get(norm);
    if (matched) {
      if (!headerIndex.has(matched)) {
        headerIndex.set(matched, colIdx);
      }
    } else {
      ignoredColumns.push(display);
    }
  }

  for (const reqHeader of REQUIRED_HEADERS) {
    if (!headerIndex.has(reqHeader)) {
      return {
        fileName,
        fatalError: `Column '${reqHeader}' is missing. Please use the template.`,
        ignoredColumns,
        totalRows: 0,
        rows: [],
        errors: [],
        warnings: [],
      };
    }
  }

  // Collect non-empty data rows with real Excel row numbers (row 1 = header)
  const nonEmptyEntries: Array<{ excelRow: number; cells: unknown[] }> = [];
  for (let i = 1; i < matrix.length; i += 1) {
    const rowArr = Array.isArray(matrix[i]) ? matrix[i] : [];
    const hasAnyValue = rowArr.some((cell) => cleanText(cell) !== '');
    if (!hasAnyValue) continue;
    nonEmptyEntries.push({ excelRow: i + 1, cells: rowArr });
  }

  if (nonEmptyEntries.length === 0) {
    return {
      fileName,
      fatalError: 'The file has no data rows.',
      ignoredColumns,
      totalRows: 0,
      rows: [],
      errors: [],
      warnings: [],
    };
  }

  if (nonEmptyEntries.length > MAX_UPLOAD_ROWS) {
    return {
      fileName,
      fatalError: `The file has ${nonEmptyEntries.length} rows. The maximum is ${MAX_UPLOAD_ROWS} per upload.`,
      ignoredColumns,
      totalRows: nonEmptyEntries.length,
      rows: [],
      errors: [],
      warnings: [],
    };
  }

  // Build case-insensitive lookup maps for dropdown lists
  const listLookup = {} as Record<HelperKey, Map<string, string>>;
  for (const key of LIST_COLUMNS) {
    const map = new Map<string, string>();
    for (const item of lists[key]) {
      const cleaned = cleanText(item);
      if (cleaned) {
        map.set(cleaned.toLowerCase(), cleaned);
      }
    }
    listLookup[key] = map;
  }

  // Build duplicate index from existing records (Date + Color name + Customer, ignoring case)
  const existingDupMap = new Map<string, string>();
  for (const rec of existingRecords) {
    const d = cleanText(rec.Date).toLowerCase();
    const cn = cleanText(rec['Color name']).toLowerCase();
    const cust = cleanText(rec.Customer).toLowerCase();
    if (d && cn && cust) {
      const key = `${d}||${cn}||${cust}`;
      if (!existingDupMap.has(key)) {
        existingDupMap.set(key, rec.ID);
      }
    }
  }

  const fileDupMap = new Map<string, number>();
  const rows: UploadRecordPayload[] = [];
  const errors: UploadIssue[] = [];
  const warnings: UploadIssue[] = [];

  const getCell = (cells: unknown[], col: UploadHeader): unknown => {
    const idx = headerIndex.get(col);
    if (idx === undefined) return '';
    return idx < cells.length ? cells[idx] : '';
  };

  for (const entry of nonEmptyEntries) {
    const { excelRow, cells } = entry;

    // Date
    const rawDate = getCell(cells, 'Date');
    let parsedDate = '';
    if (cleanText(rawDate) === '') {
      errors.push({ row: excelRow, column: 'Date', problem: 'Date is required' });
    } else {
      const d = parseUploadDate(rawDate, date1904);
      if (!d) {
        errors.push({ row: excelRow, column: 'Date', problem: 'Date is not valid' });
      } else {
        parsedDate = d;
      }
    }

    // Color name
    const colorName = cleanText(getCell(cells, 'Color name'));
    if (!colorName) {
      errors.push({
        row: excelRow,
        column: 'Color name',
        problem: 'Color name is required',
      });
    }

    // Quantity (pcs)
    const rawQty = getCell(cells, 'Quantity (pcs)');
    let parsedQty = 0;
    if (cleanText(rawQty) === '') {
      errors.push({
        row: excelRow,
        column: 'Quantity (pcs)',
        problem: 'Quantity (pcs) is required',
      });
    } else {
      const q = parseUploadQuantity(rawQty);
      if (q === null) {
        errors.push({
          row: excelRow,
          column: 'Quantity (pcs)',
          problem: 'Quantity must be a number',
        });
      } else {
        parsedQty = q;
      }
    }

    // List-backed fields
    const listValues = {} as Record<HelperKey, string>;
    for (const key of LIST_COLUMNS) {
      const rawVal = cleanText(getCell(cells, key));
      const isRequired = REQUIRED_HEADERS.includes(key);

      if (!rawVal) {
        listValues[key] = '';
        if (isRequired) {
          errors.push({
            row: excelRow,
            column: key,
            problem: `${key} is required`,
          });
        }
        continue;
      }

      const matchedSpelling = listLookup[key].get(rawVal.toLowerCase());
      if (matchedSpelling) {
        listValues[key] = matchedSpelling;
      } else {
        listValues[key] = rawVal;
        if (
          STRICT_TRACKING_CATEGORIES &&
          STRICT_LIST_COLUMNS.includes(key) &&
          lists[key].length > 0
        ) {
          errors.push({
            row: excelRow,
            column: key,
            problem: `${key} '${rawVal}' is not in the list: ${lists[key].join(', ')}`,
          });
        } else if (WARN_UNLISTED_COLUMNS.includes(key)) {
          warnings.push({
            row: excelRow,
            column: key,
            problem: 'not in the list, it will be added as typed',
          });
        }
      }
    }

    // Other optional text fields
    const setSamples = cleanText(getCell(cells, 'Set samples'));
    const remark = cleanText(getCell(cells, 'Remark'));

    // Duplicate checks (Date + Color name + Customer, ignoring case)
    if (parsedDate && colorName && listValues.Customer) {
      const dupKey = `${parsedDate.toLowerCase()}||${colorName.toLowerCase()}||${listValues.Customer.toLowerCase()}`;
      const existingId = existingDupMap.get(dupKey);
      if (existingId) {
        warnings.push({
          row: excelRow,
          column: 'Color name',
          problem: `Possible duplicate of ID ${existingId}`,
        });
      }
      const prevRow = fileDupMap.get(dupKey);
      if (prevRow !== undefined) {
        warnings.push({
          row: excelRow,
          column: 'Color name',
          problem: `Same as row ${prevRow}`,
        });
      } else {
        fileDupMap.set(dupKey, excelRow);
      }
    }

    rows.push({
      _row: excelRow,
      Date: parsedDate,
      'Color name': colorName,
      Buyer: listValues.Buyer,
      Customer: listValues.Customer,
      CTS: listValues.CTS,
      'Quantity (pcs)': parsedQty,
      'Set samples': setSamples,
      Tracking: listValues.Tracking,
      Categories: listValues.Categories,
      'Color Origin': listValues['Color Origin'],
      Remark: remark,
    });
  }

  return {
    fileName,
    fatalError: null,
    ignoredColumns,
    totalRows: rows.length,
    rows,
    errors,
    warnings,
  };
}
