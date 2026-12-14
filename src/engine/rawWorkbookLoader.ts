import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';

export type RawCellPrimitive = string | number | boolean | Date | null;

export interface RawPreviewTable {
  fileName: string;
  sheetNames: string[];
  selectedSheet: string;
  rows: RawCellPrimitive[][];
  estimatedTotalRows: number;
  maxCol: number;
  usedFallbackParser?: boolean;
}

export interface RawSheetData {
  fileName: string;
  sheetName: string;
  rows: RawCellPrimitive[][];
  rowCount: number;
  colCount: number;
}

// Keep only the single active sheet's primitive matrix in memory to avoid duplicating 700k+ rows.
let cachedSheetSession: {
  buffer: ArrayBuffer;
  fileName: string;
  sheetName: string;
  data: RawSheetData;
} | null = null;

export function clearRawSheetCache(): void {
  cachedSheetSession = null;
}

export function rawPrimitiveToDisplayText(val: RawCellPrimitive | undefined): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'string') return val;
  if (typeof val === 'number') return Number.isFinite(val) ? String(val) : '';
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (val instanceof Date) {
    if (Number.isNaN(val.getTime())) return '';
    const d = String(val.getDate()).padStart(2, '0');
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const y = val.getFullYear();
    return `${d}/${m}/${y}`;
  }
  return String(val);
}

export function rawPrimitiveToExcelValue(val: RawCellPrimitive | undefined): ExcelJS.CellValue {
  if (val === null || val === undefined) return null;
  if (val instanceof Date) return Number.isNaN(val.getTime()) ? null : new Date(val.getTime());
  return val;
}

function getFileExt(fileName?: string): string {
  const lower = (fileName ?? '').trim().toLowerCase();
  return lower.includes('.') ? lower.split('.').pop() ?? '' : '';
}

function isZipArchive(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b;
}

function excelSerialToDate(serial: number, date1904: boolean): Date | null {
  if (!Number.isFinite(serial)) return null;
  if (serial < 0 || serial > 2958465) return null;
  // Excel 1900 leap-year bug adjustment
  let days = serial;
  if (!date1904 && days > 59) {
    days -= 1;
  }
  const baseUtc = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31);
  const wholeDays = Math.floor(days);
  const fracMs = Math.round((days - wholeDays) * 86400000);
  const d = new Date(baseUtc + wholeDays * 86400000 + fracMs);
  return Number.isNaN(d.getTime()) ? null : d;
}

function isLikelyDateFormatCode(numFmtId: number, fmtCode?: string): boolean {
  if (
    (numFmtId >= 14 && numFmtId <= 22) ||
    (numFmtId >= 45 && numFmtId <= 47) ||
    (numFmtId >= 27 && numFmtId <= 36) ||
    (numFmtId >= 50 && numFmtId <= 58)
  ) {
    return true;
  }
  if (!fmtCode) return false;
  // Strip quoted strings, color/locale brackets [...], and escaped chars
  const cleaned = fmtCode
    .replace(/"[^"]*"/g, '')
    .replace(/\[[^\]]*\]/g, '')
    .replace(/\\./g, '')
    .toLowerCase();
  if (!cleaned || cleaned.includes('#') || cleaned.includes('0.0')) return false;
  return /[ymdhs]/.test(cleaned);
}

// ============================================================================
// Resilient Direct BIFF12 (.xlsb) Parser via XLSX.CFB
// Bypasses SheetJS silent safe_parse_sheet drops & sparse object OOM on 700k rows
// ============================================================================

const utf16Decoder = new TextDecoder('utf-16le');
const utf8Decoder = new TextDecoder('utf-8');

const BIFF12_ERRORS: Record<number, string> = {
  0x00: '#NULL!',
  0x07: '#DIV/0!',
  0x0f: '#VALUE!',
  0x17: '#REF!',
  0x1d: '#NAME?',
  0x24: '#NUM!',
  0x2a: '#N/A',
  0x2b: '#GETTING_DATA',
};

function readBiff12Records(
  buf: Uint8Array,
  onRecord: (rt: number, start: number, len: number) => boolean | void
): void {
  const L = buf.length;
  let pos = 0;
  while (pos < L) {
    let rt = buf[pos++];
    if (rt & 0x80) {
      if (pos >= L) break;
      rt = (rt & 0x7f) + ((buf[pos++] & 0x7f) << 7);
    }
    let len = 0;
    for (let shift = 0; shift < 28 && pos < L; shift += 7) {
      const b = buf[pos++];
      len += (b & 0x7f) << shift;
      if ((b & 0x80) === 0) break;
    }
    const recStart = pos;
    const recEnd = Math.min(L, recStart + len);
    const stop = onRecord(rt, recStart, recEnd - recStart);
    pos = recEnd;
    if (stop === true) break;
  }
}

function readU16(buf: Uint8Array, p: number): number {
  return buf[p] | (buf[p + 1] << 8);
}

function readU32(buf: Uint8Array, p: number): number {
  return (buf[p] | (buf[p + 1] << 8) | (buf[p + 2] << 16) | (buf[p + 3] << 24)) >>> 0;
}

function readI32(buf: Uint8Array, p: number): number {
  return buf[p] | (buf[p + 1] << 8) | (buf[p + 2] << 16) | (buf[p + 3] << 24);
}

function readXLWideString(buf: Uint8Array, p: number, maxEnd: number): { text: string; next: number } {
  if (p + 4 > maxEnd) return { text: '', next: maxEnd };
  const cch = readU32(buf, p);
  const strStart = p + 4;
  if (cch === 0 || cch === 0xffffffff) return { text: '', next: strStart };
  const byteLen = Math.min(cch * 2, Math.max(0, maxEnd - strStart));
  const text = utf16Decoder.decode(buf.subarray(strStart, strStart + byteLen));
  return { text, next: strStart + byteLen };
}

function readRkValue(buf: Uint8Array, p: number): number {
  const b0 = buf[p];
  const fX100 = (b0 & 1) !== 0;
  const fInt = (b0 & 2) !== 0;
  let val: number;
  if (fInt) {
    val = readI32(buf, p) >> 2;
  } else {
    const tmp = new Uint8Array(8);
    tmp[4] = b0 & 0xfc;
    tmp[5] = buf[p + 1];
    tmp[6] = buf[p + 2];
    tmp[7] = buf[p + 3];
    val = new DataView(tmp.buffer).getFloat64(0, true);
  }
  return fX100 ? val / 100 : val;
}

type CfbContainer = ReturnType<typeof XLSX.CFB.read>;

function findCfbEntry(pkg: CfbContainer, pathSuffix: string): Uint8Array | null {
  const suffixLower = pathSuffix.replace(/^\/+/, '').toLowerCase();
  const direct = XLSX.CFB.find(pkg, '/' + suffixLower) || XLSX.CFB.find(pkg, suffixLower);
  if (direct && direct.content) {
    return direct.content instanceof Uint8Array
      ? direct.content
      : new Uint8Array(direct.content);
  }
  if (Array.isArray(pkg.FullPaths) && Array.isArray(pkg.FileIndex)) {
    for (let i = 0; i < pkg.FullPaths.length; i++) {
      const fp = (pkg.FullPaths[i] || '').toLowerCase();
      if (fp.endsWith('/' + suffixLower) || fp === suffixLower) {
        const c = pkg.FileIndex[i]?.content;
        if (c) return c instanceof Uint8Array ? c : new Uint8Array(c);
      }
    }
  }
  return null;
}

interface XlsbMetadata {
  date1904: boolean;
  sheets: { name: string; hidden: number; relId: string; path: string }[];
}

function parseXlsbMetadata(pkg: CfbContainer): XlsbMetadata {
  const wbBin = findCfbEntry(pkg, 'xl/workbook.bin');
  if (!wbBin) {
    throw new Error('File .xlsb không chứa xl/workbook.bin hợp lệ.');
  }

  // Parse rels to map rId -> worksheet path
  const relMap = new Map<string, string>();
  const relsBin = findCfbEntry(pkg, 'xl/_rels/workbook.bin.rels');
  if (relsBin) {
    const relXml = utf8Decoder.decode(relsBin);
    const tagRegex = /<Relationship\b([^>]+)>/gi;
    let m: RegExpExecArray | null;
    while ((m = tagRegex.exec(relXml)) !== null) {
      const attrs = m[1];
      const idMatch = /\bId="([^"]+)"/i.exec(attrs);
      const targetMatch = /\bTarget="([^"]+)"/i.exec(attrs);
      if (idMatch && targetMatch) {
        let target = targetMatch[1].replace(/^\/+/, '');
        if (!target.toLowerCase().startsWith('xl/')) {
          target = 'xl/' + target.replace(/^\.\//, '');
        }
        relMap.set(idMatch[1], target);
      }
    }
  }

  let date1904 = false;
  const sheets: XlsbMetadata['sheets'] = [];

  readBiff12Records(wbBin, (rt, start, len) => {
    const end = start + len;
    if (rt === 0x0099 && len >= 4) {
      // BrtWbProp
      date1904 = (readU32(wbBin, start) & 0x01) !== 0;
    } else if (rt === 0x009c && len >= 12) {
      // BrtBundleSh
      const hidden = readU32(wbBin, start);
      const rel = readXLWideString(wbBin, start + 8, end);
      const nameRes = readXLWideString(wbBin, rel.next, end);
      const fallbackPath = `xl/worksheets/sheet${sheets.length + 1}.bin`;
      const path = (rel.text && relMap.get(rel.text)) || fallbackPath;
      sheets.push({
        name: nameRes.text || `Sheet${sheets.length + 1}`,
        hidden,
        relId: rel.text,
        path,
      });
    } else if (rt === 0x0084) {
      // BrtEndBook
      return true;
    }
  });

  return { date1904, sheets };
}

function parseXlsbSharedStrings(pkg: CfbContainer): string[] {
  const sstBin = findCfbEntry(pkg, 'xl/sharedStrings.bin');
  if (!sstBin) return [];
  const sst: string[] = [];

  readBiff12Records(sstBin, (rt, start, len) => {
    if (rt === 0x0013 && len >= 5) {
      // BrtSSTItem: 1 byte flags + XLWideString
      const str = readXLWideString(sstBin, start + 1, start + len);
      sst.push(str.text);
    } else if (rt === 0x00a0) {
      return true; // BrtEndSst
    }
  });

  return sst;
}

function parseXlsbDateStyleSet(pkg: CfbContainer): Set<number> {
  const dateStyleIndices = new Set<number>();
  const styBin = findCfbEntry(pkg, 'xl/styles.bin');
  if (!styBin) return dateStyleIndices;

  const customFormats = new Map<number, string>();
  let inCellXfs = false;
  let xfIndex = 0;

  readBiff12Records(styBin, (rt, start, len) => {
    if (rt === 0x002c && len >= 6) {
      // BrtFmt
      const numFmtId = readU16(styBin, start);
      const fmtCode = readXLWideString(styBin, start + 2, start + len).text;
      customFormats.set(numFmtId, fmtCode);
    } else if (rt === 0x0269) {
      // BrtBeginCellXfs
      inCellXfs = true;
      xfIndex = 0;
    } else if (rt === 0x026a) {
      // BrtEndCellXfs
      inCellXfs = false;
      return true;
    } else if (rt === 0x002f && inCellXfs && len >= 4) {
      // BrtXF
      const numFmtId = readU16(styBin, start + 2);
      if (isLikelyDateFormatCode(numFmtId, customFormats.get(numFmtId))) {
        dateStyleIndices.add(xfIndex);
      }
      xfIndex++;
    }
  });

  return dateStyleIndices;
}

function parseXlsbSheetDirect(params: {
  pkg: CfbContainer;
  meta: XlsbMetadata;
  sheetName: string;
  maxRows?: number;
  sst?: string[];
  dateStyleIndices?: Set<number>;
}): {
  rows: RawCellPrimitive[][];
  estimatedTotalRows: number;
  maxCol: number;
} {
  const { pkg, meta, sheetName, maxRows } = params;
  const sheetInfo = meta.sheets.find((s) => s.name === sheetName) ?? meta.sheets[0];
  if (!sheetInfo) {
    return { rows: [], estimatedTotalRows: 0, maxCol: 0 };
  }

  const wsBin = findCfbEntry(pkg, sheetInfo.path);
  if (!wsBin) {
    return { rows: [], estimatedTotalRows: 0, maxCol: 0 };
  }

  const sst = params.sst ?? parseXlsbSharedStrings(pkg);
  const dateStyles = params.dateStyleIndices ?? parseXlsbDateStyleSet(pkg);
  const dv = new DataView(wsBin.buffer, wsBin.byteOffset, wsBin.byteLength);

  const rows: RawCellPrimitive[][] = [];
  let currentRow = 0;
  let lastCol = -1;
  let estimatedTotalRows = 0;
  let maxCol = 0;
  let nonEmptyRowSeen = false;

  const setCell = (col: number, val: RawCellPrimitive) => {
    if (col < 0 || col >= 16384) return;
    let rowArr = rows[currentRow];
    if (!rowArr) {
      rowArr = [];
      rows[currentRow] = rowArr;
    }
    rowArr[col] = val;
    if (col + 1 > maxCol) maxCol = col + 1;
    if (val !== null && val !== '') nonEmptyRowSeen = true;
  };

  readBiff12Records(wsBin, (rt, start, len) => {
    const end = start + len;
    switch (rt) {
      case 0x0094: {
        // BrtWsDim
        if (len >= 16) {
          const rwLast = readU32(wsBin, start + 4);
          const colLast = readU32(wsBin, start + 12);
          if (rwLast < 1048576) estimatedTotalRows = rwLast + 1;
          if (colLast < 16384 && colLast + 1 > maxCol) maxCol = colLast + 1;
        }
        break;
      }
      case 0x0000: {
        // BrtRowHdr
        if (len >= 4) {
          currentRow = readU32(wsBin, start);
          lastCol = -1;
          if (
            maxRows !== undefined &&
            currentRow >= maxRows &&
            (nonEmptyRowSeen || currentRow >= 200)
          ) {
            return true;
          }
        }
        break;
      }
      case 0x0002: // BrtCellRk
      case 0x000d: {
        // BrtShortRk
        const isShort = rt === 0x000d;
        const hdrLen = isShort ? 4 : 8;
        if (len < hdrLen + 4) break;
        const col = isShort ? lastCol + 1 : readU32(wsBin, start);
        lastCol = col;
        const styleIdx =
          wsBin[start + (isShort ? 0 : 4)] |
          (wsBin[start + (isShort ? 1 : 5)] << 8) |
          (wsBin[start + (isShort ? 2 : 6)] << 16);
        const num = readRkValue(wsBin, start + hdrLen);
        const val: RawCellPrimitive = dateStyles.has(styleIdx)
          ? excelSerialToDate(num, meta.date1904) ?? num
          : num;
        setCell(col, val);
        break;
      }
      case 0x0005: // BrtCellReal
      case 0x0010: // BrtShortReal
      case 0x0009: {
        // BrtFmlaNum
        const isShort = rt === 0x0010;
        const hdrLen = isShort ? 4 : 8;
        if (len < hdrLen + 8) break;
        const col = isShort ? lastCol + 1 : readU32(wsBin, start);
        lastCol = col;
        const styleIdx =
          wsBin[start + (isShort ? 0 : 4)] |
          (wsBin[start + (isShort ? 1 : 5)] << 8) |
          (wsBin[start + (isShort ? 2 : 6)] << 16);
        const num = dv.getFloat64(start + hdrLen, true);
        const val: RawCellPrimitive = dateStyles.has(styleIdx)
          ? excelSerialToDate(num, meta.date1904) ?? num
          : num;
        setCell(col, val);
        break;
      }
      case 0x0007: // BrtCellIsst
      case 0x0012: {
        // BrtShortIsst
        const isShort = rt === 0x0012;
        const hdrLen = isShort ? 4 : 8;
        if (len < hdrLen + 4) break;
        const col = isShort ? lastCol + 1 : readU32(wsBin, start);
        lastCol = col;
        const isst = readU32(wsBin, start + hdrLen);
        setCell(col, sst[isst] ?? '');
        break;
      }
      case 0x0006: // BrtCellSt
      case 0x0011: // BrtShortSt
      case 0x0008: {
        // BrtFmlaString
        const isShort = rt === 0x0011;
        const hdrLen = isShort ? 4 : 8;
        if (len < hdrLen + 4) break;
        const col = isShort ? lastCol + 1 : readU32(wsBin, start);
        lastCol = col;
        const str = readXLWideString(wsBin, start + hdrLen, end).text;
        setCell(col, str);
        break;
      }
      case 0x003e: {
        // BrtCellRString
        if (len < 13) break;
        const col = readU32(wsBin, start);
        lastCol = col;
        const str = readXLWideString(wsBin, start + 9, end).text;
        setCell(col, str);
        break;
      }
      case 0x0004: // BrtCellBool
      case 0x000f: // BrtShortBool
      case 0x000a: {
        // BrtFmlaBool
        const isShort = rt === 0x000f;
        const hdrLen = isShort ? 4 : 8;
        if (len < hdrLen + 1) break;
        const col = isShort ? lastCol + 1 : readU32(wsBin, start);
        lastCol = col;
        setCell(col, wsBin[start + hdrLen] !== 0);
        break;
      }
      case 0x0003: // BrtCellError
      case 0x000e: // BrtShortError
      case 0x000b: {
        // BrtFmlaError
        const isShort = rt === 0x000e;
        const hdrLen = isShort ? 4 : 8;
        if (len < hdrLen + 1) break;
        const col = isShort ? lastCol + 1 : readU32(wsBin, start);
        lastCol = col;
        const errCode = wsBin[start + hdrLen];
        setCell(col, BIFF12_ERRORS[errCode] ?? '#VALUE!');
        break;
      }
      case 0x0082: {
        // BrtEndSheetData
        return true;
      }
      default:
        break;
    }
  });

  if (estimatedTotalRows < rows.length) {
    estimatedTotalRows = rows.length;
  }

  return { rows, estimatedTotalRows, maxCol };
}

// ============================================================================
// SheetJS Dense Matrix Helper + Streaming CSV Decoder
// ============================================================================

function sheetJsCellToPrimitive(sc: XLSX.CellObject | undefined): RawCellPrimitive {
  if (!sc || sc.t === 'z') return null;
  if (sc.t === 'd' && sc.v instanceof Date) return sc.v;
  if (sc.t === 'n') return typeof sc.v === 'number' ? sc.v : Number(sc.v);
  if (sc.t === 'b') return Boolean(sc.v);
  if (sc.t === 'e') return sc.w || '#VALUE!';
  if (sc.v !== undefined && sc.v !== null) return String(sc.v);
  return null;
}

function sheetJsDenseToRows(ws: XLSX.WorkSheet | undefined): {
  rows: RawCellPrimitive[][];
  estimatedTotalRows: number;
  maxCol: number;
} {
  if (!ws) return { rows: [], estimatedTotalRows: 0, maxCol: 0 };

  let estimatedTotalRows = 0;
  let maxCol = 0;
  const fullRef = (ws['!fullref'] as string | undefined) || ws['!ref'];
  if (fullRef) {
    try {
      const range = XLSX.utils.decode_range(fullRef);
      estimatedTotalRows = range.e.r + 1;
      maxCol = range.e.c + 1;
    } catch {
      // ignore invalid ref
    }
  }

  const rows: RawCellPrimitive[][] = [];
  if (Array.isArray(ws)) {
    const denseWs = ws as unknown as (XLSX.CellObject | undefined)[][];
    for (let r = 0; r < denseWs.length; r++) {
      const srcRow = denseWs[r];
      if (!Array.isArray(srcRow) || srcRow.length === 0) continue;
      let lastNonNull = -1;
      const outRow: RawCellPrimitive[] = new Array(srcRow.length);
      for (let c = 0; c < srcRow.length; c++) {
        const val = sheetJsCellToPrimitive(srcRow[c]);
        outRow[c] = val;
        if (val !== null && val !== '') lastNonNull = c;
      }
      if (lastNonNull >= 0) {
        outRow.length = lastNonNull + 1;
        rows[r] = outRow;
        if (lastNonNull + 1 > maxCol) maxCol = lastNonNull + 1;
      }
    }
  } else {
    // Fallback if sparse object
    for (const key of Object.keys(ws)) {
      if (key.startsWith('!')) continue;
      const pos = XLSX.utils.decode_cell(key);
      const val = sheetJsCellToPrimitive(ws[key] as XLSX.CellObject);
      if (val === null || val === '') continue;
      if (!rows[pos.r]) rows[pos.r] = [];
      rows[pos.r][pos.c] = val;
      if (pos.c + 1 > maxCol) maxCol = pos.c + 1;
    }
  }

  if (estimatedTotalRows < rows.length) estimatedTotalRows = rows.length;
  return { rows, estimatedTotalRows, maxCol };
}

function detectCsvDelimiter(firstLine: string): string {
  let commas = 0;
  let semis = 0;
  let tabs = 0;
  let inQuotes = false;
  for (let i = 0; i < firstLine.length; i++) {
    const ch = firstLine[i];
    if (ch === '"') inQuotes = !inQuotes;
    else if (!inQuotes) {
      if (ch === ',') commas++;
      else if (ch === ';') semis++;
      else if (ch === '\t') tabs++;
    }
  }
  if (semis > commas && semis >= tabs) return ';';
  if (tabs > commas && tabs > semis) return '\t';
  return ',';
}

function coerceCsvToken(raw: string, wasQuoted: boolean): RawCellPrimitive {
  if (raw === '') return null;
  if (!wasQuoted) {
    const upper = raw.trim().toUpperCase();
    if (upper === 'TRUE') return true;
    if (upper === 'FALSE') return false;
    // Keep leading-zero IDs (e.g. "00123") as strings, coerce standard numbers
    const trimmed = raw.trim();
    if (
      /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(trimmed) &&
      trimmed.length <= 15
    ) {
      const n = Number(trimmed);
      if (Number.isFinite(n)) return n;
    }
  }
  return raw;
}

function decodeCsvSlice(bytes: Uint8Array): { encoding: string; offset: number } {
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return { encoding: 'utf-8', offset: 3 };
  }
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return { encoding: 'utf-16le', offset: 2 };
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return { encoding: 'utf-16be', offset: 2 };
  }
  // Test first 64KB as strict UTF-8
  try {
    const sampleLen = Math.min(bytes.length, 65536);
    new TextDecoder('utf-8', { fatal: true }).decode(bytes.subarray(0, sampleLen));
    return { encoding: 'utf-8', offset: 0 };
  } catch {
    try {
      new TextDecoder('windows-1258');
      return { encoding: 'windows-1258', offset: 0 };
    } catch {
      return { encoding: 'latin1', offset: 0 };
    }
  }
}

function parseCsvIntoRows(bytes: Uint8Array, maxRows?: number): {
  rows: RawCellPrimitive[][];
  maxCol: number;
} {
  const { encoding, offset } = decodeCsvSlice(bytes);
  const decoder = new TextDecoder(encoding);

  const rows: RawCellPrimitive[][] = [];
  let maxCol = 0;
  let delimiter: string | null = null;

  let currentRow: RawCellPrimitive[] = [];
  let field = '';
  let inQuotes = false;
  let wasQuoted = false;
  let pendingCr = false;

  const CHUNK_SIZE = 2 * 1024 * 1024; // 2MB chunks to handle 100MB+ CSVs smoothly
  const endOffset = maxRows !== undefined ? Math.min(bytes.length, offset + 512 * 1024) : bytes.length;

  const finishField = () => {
    currentRow.push(coerceCsvToken(field, wasQuoted));
    field = '';
    wasQuoted = false;
  };

  const finishRow = (): boolean => {
    finishField();
    // Trim trailing nulls
    let lastNonNull = currentRow.length - 1;
    while (lastNonNull >= 0 && (currentRow[lastNonNull] === null || currentRow[lastNonNull] === '')) {
      lastNonNull--;
    }
    if (lastNonNull >= 0) {
      currentRow.length = lastNonNull + 1;
      rows.push(currentRow);
      if (currentRow.length > maxCol) maxCol = currentRow.length;
    } else if (rows.length > 0 || currentRow.length > 1) {
      rows.push([]);
    }
    currentRow = [];
    return maxRows !== undefined && rows.length >= maxRows;
  };

  let stopEarly = false;
  for (let pos = offset; pos < endOffset && !stopEarly; pos += CHUNK_SIZE) {
    const isLast = pos + CHUNK_SIZE >= endOffset;
    const chunkText = decoder.decode(bytes.subarray(pos, Math.min(endOffset, pos + CHUNK_SIZE)), {
      stream: !isLast,
    });

    if (delimiter === null && chunkText.length > 0) {
      const nlIdx = chunkText.indexOf('\n');
      const firstLine = nlIdx >= 0 ? chunkText.slice(0, nlIdx) : chunkText.slice(0, 4096);
      delimiter = detectCsvDelimiter(firstLine);
    }
    const delim = delimiter ?? ',';

    for (let i = 0; i < chunkText.length; i++) {
      const ch = chunkText[i];
      if (pendingCr) {
        pendingCr = false;
        if (ch === '\n') continue;
      }

      if (inQuotes) {
        if (ch === '"') {
          if (i + 1 < chunkText.length && chunkText[i + 1] === '"') {
            field += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          field += ch;
        }
      } else {
        if (ch === '"' && field.length === 0) {
          inQuotes = true;
          wasQuoted = true;
        } else if (ch === delim) {
          finishField();
        } else if (ch === '\r') {
          pendingCr = true;
          if (finishRow()) {
            stopEarly = true;
            break;
          }
        } else if (ch === '\n') {
          if (finishRow()) {
            stopEarly = true;
            break;
          }
        } else {
          field += ch;
        }
      }
    }
  }

  if (!stopEarly && (field.length > 0 || currentRow.length > 0)) {
    finishRow();
  }

  return { rows, maxCol };
}

function pickDefaultSheetName(sheetNames: string[]): string {
  return (
    sheetNames.find((n) => n.trim().toUpperCase() === 'DATA BI') ??
    sheetNames.find((n) => n.trim().toUpperCase().includes('DATA')) ??
    sheetNames[0]
  );
}

// ============================================================================
// Public API: Fast Preview & Cached Single-Sheet Loader
// ============================================================================

export async function loadRawPreviewTable(
  buffer: ArrayBuffer,
  fileName: string,
  overrideSheet?: string,
  previewRowLimit = 40
): Promise<RawPreviewTable> {
  const bytes = new Uint8Array(buffer);
  const ext = getFileExt(fileName);

  // CSV fast head preview
  if (ext === 'csv' || (!ext && !isZipArchive(bytes))) {
    const parsed = parseCsvIntoRows(bytes, previewRowLimit);
    if (parsed.rows.length === 0) {
      throw new Error('File CSV trống, không có dữ liệu.');
    }
    // Estimate total rows from file size vs sampled bytes
    const sampleBytes = Math.min(bytes.length, 512 * 1024);
    const est =
      sampleBytes < bytes.length
        ? Math.max(parsed.rows.length, Math.round((parsed.rows.length / sampleBytes) * bytes.length))
        : parsed.rows.length;
    return {
      fileName,
      sheetNames: ['CSV'],
      selectedSheet: 'CSV',
      rows: parsed.rows,
      estimatedTotalRows: est,
      maxCol: parsed.maxCol,
    };
  }

  // XLSB fast preview + resilient BIFF12 direct fallback
  if (ext === 'xlsb' || ext === 'xls') {
    let sheetNames: string[] = [];
    let selectedSheet = '';
    let result: { rows: RawCellPrimitive[][]; estimatedTotalRows: number; maxCol: number } = {
      rows: [],
      estimatedTotalRows: 0,
      maxCol: 0,
    };
    let usedFallback = false;

    try {
      // Read sheet names quickly first so we only parse the selected sheet
      const bookMeta = XLSX.read(bytes, { type: 'array', bookSheets: true });
      sheetNames = bookMeta.SheetNames ?? [];
      if (sheetNames.length > 0) {
        selectedSheet =
          overrideSheet && sheetNames.includes(overrideSheet)
            ? overrideSheet
            : pickDefaultSheetName(sheetNames);

        const previewWb = XLSX.read(bytes, {
          type: 'array',
          dense: true,
          sheets: selectedSheet,
          sheetRows: previewRowLimit,
          cellFormula: false,
          cellHTML: false,
          cellText: false,
          cellStyles: false,
          cellDates: true,
        });
        result = sheetJsDenseToRows(previewWb.Sheets[selectedSheet]);
      }
    } catch {
      // Fall through to direct CFB/BIFF12 reader below
    }

    // Resilient fallback if SheetJS dropped the sheet silently or failed
    if (ext === 'xlsb' && (sheetNames.length === 0 || result.rows.every((r) => !r || r.length === 0))) {
      const pkg = XLSX.CFB.read(bytes, { type: 'array' });
      const meta = parseXlsbMetadata(pkg);
      if (meta.sheets.length > 0) {
        if (sheetNames.length === 0) {
          const visibleSheets = meta.sheets.filter((s) => s.hidden === 0).map((s) => s.name);
          sheetNames = visibleSheets.length > 0 ? visibleSheets : meta.sheets.map((s) => s.name);
        }
        selectedSheet =
          overrideSheet && sheetNames.includes(overrideSheet)
            ? overrideSheet
            : pickDefaultSheetName(sheetNames);
        result = parseXlsbSheetDirect({
          pkg,
          meta,
          sheetName: selectedSheet,
          maxRows: previewRowLimit,
        });
        usedFallback = true;
      }
    }

    if (sheetNames.length === 0) {
      throw new Error('File Excel nhị phân không có sheet nào đọc được.');
    }

    return {
      fileName,
      sheetNames,
      selectedSheet,
      rows: result.rows,
      estimatedTotalRows: result.estimatedTotalRows,
      maxCol: result.maxCol,
      usedFallbackParser: usedFallback,
    };
  }

  // XLSX fast preview via SheetJS dense + sheetRows (fallback to ExcelJS if needed)
  try {
    const bookMeta = XLSX.read(bytes, { type: 'array', bookSheets: true });
    const sheetNames = bookMeta.SheetNames ?? [];
    if (sheetNames.length > 0) {
      const selectedSheet =
        overrideSheet && sheetNames.includes(overrideSheet)
          ? overrideSheet
          : pickDefaultSheetName(sheetNames);
      const previewWb = XLSX.read(bytes, {
        type: 'array',
        dense: true,
        sheets: selectedSheet,
        sheetRows: previewRowLimit,
        cellFormula: false,
        cellHTML: false,
        cellText: false,
        cellStyles: false,
        cellDates: true,
      });
      const result = sheetJsDenseToRows(previewWb.Sheets[selectedSheet]);
      if (result.rows.some((r) => r && r.length > 0)) {
        return {
          fileName,
          sheetNames,
          selectedSheet,
          rows: result.rows,
          estimatedTotalRows: result.estimatedTotalRows,
          maxCol: result.maxCol,
        };
      }
    }
  } catch {
    // fallback to ExcelJS below
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  const sheetNames = wb.worksheets.map((w) => w.name);
  if (sheetNames.length === 0) {
    throw new Error('File raw không có sheet nào.');
  }
  const selectedSheet =
    overrideSheet && sheetNames.includes(overrideSheet)
      ? overrideSheet
      : pickDefaultSheetName(sheetNames);
  const ws = wb.getWorksheet(selectedSheet)!;
  const rows: RawCellPrimitive[][] = [];
  const limit = Math.min(previewRowLimit, ws.rowCount || previewRowLimit);
  let maxCol = ws.columnCount || 0;
  for (let r = 1; r <= limit; r++) {
    const row = ws.getRow(r);
    const out: RawCellPrimitive[] = [];
    const colLim = Math.max(41, ws.columnCount || 41);
    let lastNonNull = -1;
    for (let c = 1; c <= colLim; c++) {
      const v = row.getCell(c).value;
      let prim: RawCellPrimitive = null;
      if (v === null || v === undefined) prim = null;
      else if (typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean') prim = v;
      else if (v instanceof Date) prim = v;
      else if (typeof v === 'object' && 'result' in v) {
        const res = (v as { result?: unknown }).result;
        if (typeof res === 'string' || typeof res === 'number' || typeof res === 'boolean') prim = res;
        else if (res instanceof Date) prim = res;
      }
      out[c - 1] = prim;
      if (prim !== null && prim !== '') lastNonNull = c - 1;
    }
    if (lastNonNull >= 0) {
      out.length = lastNonNull + 1;
      rows[r - 1] = out;
      if (lastNonNull + 1 > maxCol) maxCol = lastNonNull + 1;
    }
  }

  return {
    fileName,
    sheetNames,
    selectedSheet,
    rows,
    estimatedTotalRows: ws.rowCount || rows.length,
    maxCol,
  };
}

export async function loadFullRawSheetData(
  buffer: ArrayBuffer,
  sheetName: string,
  fileName = ''
): Promise<RawSheetData> {
  if (
    cachedSheetSession &&
    cachedSheetSession.buffer === buffer &&
    cachedSheetSession.sheetName === sheetName
  ) {
    return cachedSheetSession.data;
  }

  // Release any previous cached sheet immediately before parsing a new large sheet
  cachedSheetSession = null;

  const bytes = new Uint8Array(buffer);
  const ext = getFileExt(fileName);
  let rows: RawCellPrimitive[][] = [];
  let colCount = 0;

  if (ext === 'csv' || (!ext && !isZipArchive(bytes))) {
    const parsed = parseCsvIntoRows(bytes);
    rows = parsed.rows;
    colCount = parsed.maxCol;
  } else if (ext === 'xlsb') {
    // For .xlsb, direct BIFF12 parser streams directly into compact primitive arrays
    // without allocating 10-28M intermediate SheetJS {t, v} wrapper objects.
    const pkg = XLSX.CFB.read(bytes, { type: 'array' });
    const meta = parseXlsbMetadata(pkg);
    const direct = parseXlsbSheetDirect({
      pkg,
      meta,
      sheetName,
    });
    rows = direct.rows;
    colCount = direct.maxCol;

    // Fallback to SheetJS dense if direct parser found 0 rows (e.g. non-standard sheet rel)
    if (rows.length === 0) {
      const sWb = XLSX.read(bytes, {
        type: 'array',
        dense: true,
        sheets: sheetName,
        cellFormula: false,
        cellHTML: false,
        cellText: false,
        cellStyles: false,
        cellDates: true,
      });
      const denseRes = sheetJsDenseToRows(sWb.Sheets[sheetName]);
      rows = denseRes.rows;
      colCount = denseRes.maxCol;
    }
  } else if (ext === 'xls') {
    const sWb = XLSX.read(bytes, {
      type: 'array',
      dense: true,
      sheets: sheetName,
      cellFormula: false,
      cellHTML: false,
      cellText: false,
      cellStyles: false,
      cellDates: true,
    });
    const denseRes = sheetJsDenseToRows(sWb.Sheets[sheetName]);
    rows = denseRes.rows;
    colCount = denseRes.maxCol;
  } else {
    // .xlsx or auto-detect
    let loaded = false;
    try {
      const sWb = XLSX.read(bytes, {
        type: 'array',
        dense: true,
        sheets: sheetName,
        cellFormula: false,
        cellHTML: false,
        cellText: false,
        cellStyles: false,
        cellDates: true,
      });
      const denseRes = sheetJsDenseToRows(sWb.Sheets[sheetName]);
      if (denseRes.rows.length > 0 || sWb.Sheets[sheetName]) {
        rows = denseRes.rows;
        colCount = denseRes.maxCol;
        loaded = true;
      }
    } catch {
      // Fallback below
    }

    if (!loaded && isZipArchive(bytes)) {
      // Check if it's actually an .xlsb without filename extension
      try {
        const pkg = XLSX.CFB.read(bytes, { type: 'array' });
        if (findCfbEntry(pkg, 'xl/workbook.bin')) {
          const meta = parseXlsbMetadata(pkg);
          const direct = parseXlsbSheetDirect({ pkg, meta, sheetName });
          rows = direct.rows;
          colCount = direct.maxCol;
          loaded = true;
        }
      } catch {
        // Not xlsb
      }
    }

    if (!loaded) {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buffer);
      const ws = wb.getWorksheet(sheetName);
      if (!ws) {
        throw new Error(`Không tìm thấy sheet "${sheetName}" trong file raw.`);
      }
      colCount = ws.columnCount || 41;
      for (let r = 1; r <= ws.rowCount; r++) {
        const row = ws.getRow(r);
        const out: RawCellPrimitive[] = [];
        let lastNonNull = -1;
        for (let c = 1; c <= colCount; c++) {
          const v = row.getCell(c).value;
          let prim: RawCellPrimitive = null;
          if (typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean') prim = v;
          else if (v instanceof Date) prim = v;
          else if (v && typeof v === 'object') {
            if ('result' in v) {
              const res = (v as { result?: unknown }).result;
              if (typeof res === 'string' || typeof res === 'number' || typeof res === 'boolean') prim = res;
              else if (res instanceof Date) prim = res;
            } else if ('richText' in v && Array.isArray((v as { richText: { text?: string }[] }).richText)) {
              prim = (v as { richText: { text?: string }[] }).richText.map((t) => t.text ?? '').join('');
            } else if ('text' in v && typeof (v as { text?: unknown }).text === 'string') {
              prim = (v as { text: string }).text;
            }
          }
          out[c - 1] = prim;
          if (prim !== null && prim !== '') lastNonNull = c - 1;
        }
        if (lastNonNull >= 0) {
          out.length = lastNonNull + 1;
          rows[r - 1] = out;
        }
      }
    }
  }

  const data: RawSheetData = {
    fileName,
    sheetName,
    rows,
    rowCount: rows.length,
    colCount: Math.max(colCount, 41),
  };

  cachedSheetSession = {
    buffer,
    fileName,
    sheetName,
    data,
  };

  return data;
}
