import type ExcelJS from 'exceljs';
import { HyperFormula } from 'hyperformula';

const SUPPORTED_FUNCTIONS_SET: Set<string> = new Set(
  HyperFormula.getRegisteredFunctionNames('enGB').map((fn) => fn.toUpperCase())
);

export const EXCEL_ERROR_TOKENS = [
  '#N/A',
  '#REF!',
  '#VALUE!',
  '#NAME?',
  '#DIV/0!',
  '#NUM!',
  '#NULL!',
  '#SPILL!',
  '#CALC!',
  '#ERROR!',
] as const;

export const INVALID_FILENAME_CHARS_REGEX = /[\\/:*?"<>|]/;

export function hasInvalidFilenameChars(text: string): boolean {
  return INVALID_FILENAME_CHARS_REGEX.test(text);
}

export function getInvalidFilenameChars(text: string): string[] {
  const matches = text.match(/[\\/:*?"<>|]/g);
  return matches ? Array.from(new Set(matches)) : [];
}

export function colIndexToLetter(colIndex: number): string {
  let temp = colIndex;
  let letter = '';
  while (temp > 0) {
    const rem = (temp - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    temp = Math.floor((temp - 1) / 26);
  }
  return letter;
}

export function letterToColIndex(letters: string): number {
  const upper = letters.toUpperCase();
  let result = 0;
  for (let i = 0; i < upper.length; i++) {
    result = result * 26 + (upper.charCodeAt(i) - 64);
  }
  return result;
}

export function parseCellAddress(address: string): { col: number; row: number } | null {
  const m = address.trim().match(/^\$?([A-Z]{1,3})\$?(\d+)$/i);
  if (!m) return null;
  return {
    col: letterToColIndex(m[1]),
    row: parseInt(m[2], 10),
  };
}

export function dateToExcelSerial(date: Date, date1904 = false): number {
  const utcMs = Date.UTC(
    date.getUTCFullYear(),
    date.getUTCMonth(),
    date.getUTCDate(),
    date.getUTCHours(),
    date.getUTCMinutes(),
    date.getUTCSeconds(),
    date.getUTCMilliseconds()
  );
  const epochMs = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  return (utcMs - epochMs) / 86400000;
}

export function isDashOrEmptyValue(val: unknown): boolean {
  if (val === null || val === undefined) return true;
  if (typeof val === 'string') {
    const t = val.trim();
    return t === '' || t === '-' || t === '—' || t === '–';
  }
  return false;
}

export function isExcelErrorValue(val: unknown): boolean {
  if (typeof val === 'string') {
    const trimmed = val.trim().toUpperCase();
    return EXCEL_ERROR_TOKENS.some((err) => trimmed === err || trimmed.startsWith('#'));
  }
  if (val && typeof val === 'object') {
    const obj = val as Record<string, unknown>;
    if ('error' in obj && typeof obj.error === 'string') return true;
    if ('value' in obj && typeof obj.value === 'string' && obj.value.startsWith('#')) return true;
  }
  return false;
}

export function extractPrimitiveValue(
  val: ExcelJS.CellValue,
  date1904 = false
): string | number | boolean | null {
  if (val === null || val === undefined) return null;
  if (typeof val === 'string' || typeof val === 'number' || typeof val === 'boolean') {
    return val;
  }
  if (val instanceof Date) {
    return dateToExcelSerial(val, date1904);
  }
  if (typeof val === 'object') {
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((rt) => rt.text ?? '').join('');
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text;
    }
    if ('error' in val && typeof val.error === 'string') {
      return val.error;
    }
    if ('formula' in val || 'sharedFormula' in val) {
      const fObj = val as { result?: ExcelJS.CellValue };
      if (fObj.result !== undefined) {
        return extractPrimitiveValue(fObj.result, date1904);
      }
      return null;
    }
  }
  return String(val);
}

export function extractDisplayText(val: ExcelJS.CellValue): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'string') return val;
  if (typeof val === 'number') return String(val);
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (val instanceof Date) {
    const d = String(val.getDate()).padStart(2, '0');
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const y = val.getFullYear();
    return `${d}/${m}/${y}`;
  }
  if (typeof val === 'object') {
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((rt) => rt.text ?? '').join('');
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text;
    }
    if ('error' in val && typeof val.error === 'string') {
      return val.error;
    }
    if ('formula' in val || 'sharedFormula' in val) {
      const fObj = val as { result?: ExcelJS.CellValue };
      if (fObj.result !== undefined) {
        return extractDisplayText(fObj.result);
      }
      return '';
    }
  }
  return String(val);
}

export function ensureLeadingEquals(formula: string): string {
  let trimmed = formula.trim();
  if (trimmed.startsWith('{') && trimmed.endsWith('}')) {
    trimmed = trimmed.slice(1, -1).trim();
  }
  if (trimmed.startsWith('=')) return trimmed;
  if (trimmed.startsWith('+')) return `=${trimmed.slice(1)}`;
  return `=${trimmed}`;
}

export function stripLeadingEquals(formula: string): string {
  const trimmed = formula.trim();
  return trimmed.startsWith('=') ? trimmed.slice(1) : trimmed;
}

/**
 * Resolves all formulas (including shared formulas) in an ExcelJS worksheet
 * and returns a map of "row:col" -> formula string (with leading "=").
 */
export function resolveWorksheetFormulas(ws: ExcelJS.Worksheet): Map<string, string> {
  const masterFormulas = new Map<string, { row: number; col: number; formula: string }>();
  const resolved = new Map<string, string>();

  ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      const v = cell.value;
      if (v && typeof v === 'object' && 'formula' in v && typeof v.formula === 'string') {
        const eqFormula = ensureLeadingEquals(v.formula);
        const addr = `${colIndexToLetter(colNumber)}${rowNumber}`;
        masterFormulas.set(addr, { row: rowNumber, col: colNumber, formula: eqFormula });
        resolved.set(`${rowNumber}:${colNumber}`, eqFormula);
      }
    });
  });

  ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      const key = `${rowNumber}:${colNumber}`;
      if (resolved.has(key)) return;
      const v = cell.value;
      if (v && typeof v === 'object' && 'sharedFormula' in v && typeof v.sharedFormula === 'string') {
        const masterKey = v.sharedFormula.replace(/\$/g, '').toUpperCase();
        const master = masterFormulas.get(masterKey);
        if (master) {
          const shifted = shiftFormula(
            master.formula,
            rowNumber - master.row,
            colNumber - master.col
          );
          resolved.set(key, shifted);
        }
      }
    });
  });

  return resolved;
}

/**
 * Shifts relative cell references inside an Excel formula by (rowDelta, colDelta),
 * preserving string literals ("...") and sheet prefixes ('...'! or Sheet!).
 */
export function shiftFormula(formula: string, rowDelta: number, colDelta = 0): string {
  if (rowDelta === 0 && colDelta === 0) return ensureLeadingEquals(formula);

  const raw = ensureLeadingEquals(formula);
  let out = '';
  let i = 0;

  while (i < raw.length) {
    const ch = raw[i];

    // Skip double-quoted string literal
    if (ch === '"') {
      let j = i + 1;
      while (j < raw.length) {
        if (raw[j] === '"' && raw[j + 1] === '"') {
          j += 2;
          continue;
        }
        if (raw[j] === '"') {
          j++;
          break;
        }
        j++;
      }
      out += raw.slice(i, j);
      i = j;
      continue;
    }

    // Skip single-quoted sheet name up to '!'
    if (ch === "'") {
      let j = i + 1;
      while (j < raw.length) {
        if (raw[j] === "'" && raw[j + 1] === "'") {
          j += 2;
          continue;
        }
        if (raw[j] === "'") {
          j++;
          break;
        }
        j++;
      }
      if (raw[j] === '!') {
        j++;
      }
      out += raw.slice(i, j);
      i = j;
      continue;
    }

    // Check cell reference at boundary (exclude '!' after digits so T1!A2 never shifts sheet name)
    const prevChar = i > 0 ? raw[i - 1] : '';
    const atBoundary = i === 0 || !/[A-Za-z0-9_.]/.test(prevChar);
    if (atBoundary) {
      const slice = raw.slice(i);
      const refMatch = slice.match(/^(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(!])/i);
      if (refMatch) {
        const [full, colDollar, colLetters, rowDollar, rowDigits] = refMatch;
        const colIdx = letterToColIndex(colLetters);
        const rowNum = parseInt(rowDigits, 10);

        if (colIdx >= 1 && colIdx <= 16384 && rowNum >= 1 && rowNum <= 1048576) {
          const newCol = colDollar ? colLetters.toUpperCase() : colIndexToLetter(Math.max(1, colIdx + colDelta));
          const newRow = rowDollar ? rowNum : Math.max(1, rowNum + rowDelta);
          out += `${colDollar}${newCol}${rowDollar}${newRow}`;
          i += full.length;
          continue;
        }
      }
    }

    out += ch;
    i++;
  }

  return out;
}

/**
 * Normalizes a formula relative to `currentRow` so rows following the same pattern
 * produce the exact same normalized string (e.g., C2 on row 2 -> C{ROW}, $A$1 -> $A$1).
 */
export function normalizeFormulaPattern(formula: string, currentRow: number): string {
  const raw = ensureLeadingEquals(formula).replace(/\s+/g, '');
  let out = '';
  let i = 0;

  while (i < raw.length) {
    const ch = raw[i];
    if (ch === '"') {
      let j = i + 1;
      while (j < raw.length) {
        if (raw[j] === '"' && raw[j + 1] === '"') {
          j += 2;
          continue;
        }
        if (raw[j] === '"') {
          j++;
          break;
        }
        j++;
      }
      out += raw.slice(i, j);
      i = j;
      continue;
    }

    if (ch === "'") {
      let j = i + 1;
      while (j < raw.length) {
        if (raw[j] === "'" && raw[j + 1] === "'") {
          j += 2;
          continue;
        }
        if (raw[j] === "'") {
          j++;
          break;
        }
        j++;
      }
      if (raw[j] === '!') j++;
      out += raw.slice(i, j);
      i = j;
      continue;
    }

    const prevChar = i > 0 ? raw[i - 1] : '';
    const atBoundary = i === 0 || !/[A-Za-z0-9_.]/.test(prevChar);
    if (atBoundary) {
      const slice = raw.slice(i);
      const refMatch = slice.match(/^(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(!])/i);
      if (refMatch) {
        const [full, colDollar, colLetters, rowDollar, rowDigits] = refMatch;
        const colIdx = letterToColIndex(colLetters);
        const rowNum = parseInt(rowDigits, 10);
        if (colIdx >= 1 && colIdx <= 16384 && rowNum >= 1 && rowNum <= 1048576) {
          if (rowDollar) {
            out += `${colDollar}${colLetters.toUpperCase()}$${rowNum}`;
          } else {
            const delta = rowNum - currentRow;
            const deltaTag = delta === 0 ? '{ROW}' : delta > 0 ? `{ROW+${delta}}` : `{ROW${delta}}`;
            out += `${colDollar}${colLetters.toUpperCase()}${deltaTag}`;
          }
          i += full.length;
          continue;
        }
      }
    }

    out += ch;
    i++;
  }

  return out;
}

export function stripStringLiterals(formula: string): string {
  return formula.replace(/"([^"]|"")*"/g, '""');
}

export function extractReferencedSheets(formula: string, allSheetNames: string[]): string[] {
  const withoutStrings = stripStringLiterals(formula);
  const found = new Set<string>();

  for (const sheet of allSheetNames) {
    const escaped = sheet.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const quotedRegex = new RegExp(`'${escaped}'!`, 'i');
    const plainRegex = new RegExp(`(^|[^A-Za-z0-9_'])${escaped}!`, 'i');
    if (quotedRegex.test(withoutStrings) || plainRegex.test(withoutStrings)) {
      found.add(sheet);
    }
  }

  return Array.from(found);
}

export function extractFunctionNames(formula: string): string[] {
  const withoutStrings = stripStringLiterals(formula);
  const matches = withoutStrings.matchAll(/([A-Z0-9_.]+)\s*\(/gi);
  const funcs = new Set<string>();
  for (const m of matches) {
    funcs.add(m[1].toUpperCase());
  }
  return Array.from(funcs);
}

const TRANSPILABLE_FUNCTIONS_SET = new Set(['CONCAT', 'XMATCH']);

export function detectUnsupportedFunctions(formula: string): string[] {
  const funcs = extractFunctionNames(formula);
  const unsupported: string[] = [];

  for (const fn of funcs) {
    let clean = fn;
    if (clean.startsWith('_XLFN.')) clean = clean.slice(6);
    else if (clean.startsWith('_XLWS.')) clean = clean.slice(6);
    if (!SUPPORTED_FUNCTIONS_SET.has(clean) && !TRANSPILABLE_FUNCTIONS_SET.has(clean)) {
      unsupported.push(fn);
    }
  }

  // Also flag structured table references e.g. Table1[Column]
  const withoutStrings = stripStringLiterals(formula).replace(/'[^']*'!/g, '');
  if (/[A-Za-z0-9_]+\[[^\]]+\]/.test(withoutStrings)) {
    unsupported.push('StructuredReference[]');
  }

  return Array.from(new Set(unsupported));
}

function splitTopLevelFormulaArgs(argsText: string): string[] {
  const args: string[] = [];
  let depth = 0;
  let inString = false;
  let inSingleQuote = false;
  let start = 0;

  for (let i = 0; i < argsText.length; i++) {
    const ch = argsText[i];
    if (inString) {
      if (ch === '"' && argsText[i + 1] === '"') {
        i++;
      } else if (ch === '"') {
        inString = false;
      }
      continue;
    }
    if (inSingleQuote) {
      if (ch === "'" && argsText[i + 1] === "'") {
        i++;
      } else if (ch === "'") {
        inSingleQuote = false;
      }
      continue;
    }
    if (ch === '"') {
      inString = true;
    } else if (ch === "'") {
      inSingleQuote = true;
    } else if (ch === '(') {
      depth++;
    } else if (ch === ')') {
      depth--;
    } else if (ch === ',' && depth === 0) {
      args.push(argsText.slice(start, i));
      start = i + 1;
    }
  }
  args.push(argsText.slice(start));
  return args;
}

function rewriteXmatchCalls(formula: string): string {
  let current = formula;
  let searchFrom = 0;

  while (searchFrom < current.length) {
    const match = current.slice(searchFrom).match(/(?:_xlfn\.)?XMATCH\s*\(/i);
    if (!match || match.index === undefined) break;

    const callStart = searchFrom + match.index;
    const prevChar = callStart > 0 ? current[callStart - 1] : '';
    if (prevChar && /[A-Za-z0-9_.]/.test(prevChar)) {
      searchFrom = callStart + match[0].length;
      continue;
    }

    const openParenIdx = callStart + match[0].length - 1;
    let depth = 1;
    let inString = false;
    let inSingleQuote = false;
    let closeParenIdx = -1;

    for (let i = openParenIdx + 1; i < current.length; i++) {
      const ch = current[i];
      if (inString) {
        if (ch === '"' && current[i + 1] === '"') i++;
        else if (ch === '"') inString = false;
        continue;
      }
      if (inSingleQuote) {
        if (ch === "'" && current[i + 1] === "'") i++;
        else if (ch === "'") inSingleQuote = false;
        continue;
      }
      if (ch === '"') inString = true;
      else if (ch === "'") inSingleQuote = true;
      else if (ch === '(') depth++;
      else if (ch === ')') {
        depth--;
        if (depth === 0) {
          closeParenIdx = i;
          break;
        }
      }
    }

    if (closeParenIdx === -1) break;

    const rawArgs = splitTopLevelFormulaArgs(current.slice(openParenIdx + 1, closeParenIdx));
    if (rawArgs.length >= 2 && rawArgs.length <= 3) {
      const lookup = rawArgs[0].trim();
      const arr = rawArgs[1].trim();
      const rawMode = rawArgs[2]?.trim() ?? '';
      // XMATCH default match_mode is 0 (exact), wildcard mode 2 also uses MATCH(..., 0)
      const matchMode = !rawMode || rawMode === '2' ? '0' : rawMode;
      const replacement = `MATCH(${lookup},${arr},${matchMode})`;
      current = current.slice(0, callStart) + replacement + current.slice(closeParenIdx + 1);
      searchFrom = callStart + 6; // continue inside nested calls if any
    } else {
      searchFrom = openParenIdx + 1;
    }
  }

  return current;
}

export function sanitizeFormulaForHyperFormula(formula: string): string {
  let f = ensureLeadingEquals(formula);

  // Strip Excel 365 '@' implicit intersection and convert bare TRUE/FALSE literals -> TRUE()/FALSE()
  let out = '';
  let i = 0;
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"') {
      let j = i + 1;
      while (j < f.length) {
        if (f[j] === '"' && f[j + 1] === '"') {
          j += 2;
          continue;
        }
        if (f[j] === '"') {
          j++;
          break;
        }
        j++;
      }
      out += f.slice(i, j);
      i = j;
      continue;
    }

    if (ch === "'") {
      let j = i + 1;
      while (j < f.length) {
        if (f[j] === "'" && f[j + 1] === "'") {
          j += 2;
          continue;
        }
        if (f[j] === "'") {
          j++;
          break;
        }
        j++;
      }
      if (f[j] === '!') j++;
      out += f.slice(i, j);
      i = j;
      continue;
    }

    if (ch === '@' && (i === 1 || /[=(,+\-*/<>&^ ]/.test(f[i - 1]))) {
      i++;
      continue;
    }

    // Convert bare boolean literals TRUE / FALSE to TRUE() / FALSE() required by HyperFormula
    const prevChar = i > 0 ? f[i - 1] : '';
    const atBoundary = i === 0 || !/[A-Za-z0-9_.]/.test(prevChar);
    if (atBoundary) {
      const boolMatch = f.slice(i).match(/^(TRUE|FALSE)(?![A-Za-z0-9_.!(])/i);
      if (boolMatch) {
        out += `${boolMatch[1].toUpperCase()}()`;
        i += boolMatch[1].length;
        continue;
      }
    }

    out += ch;
    i++;
  }
  f = out;

  // Strip _xlfn.SINGLE( -> (
  f = f.replace(/_xlfn\.SINGLE\s*\(/gi, '(');

  // Rewrite CONCAT( / _xlfn.CONCAT( -> TEXTJOIN("",FALSE(), (supports both ranges and scalars)
  f = f.replace(/(^|[^A-Za-z0-9_.])(?:_xlfn\.)?CONCAT\s*\(/gi, '$1TEXTJOIN("",FALSE(),');

  // Rewrite XMATCH( -> MATCH( with exact match default
  f = rewriteXmatchCalls(f);

  // Strip _xlfn.FUNC( / _xlws.FUNC( when HyperFormula supports FUNC
  f = f.replace(/(?:_xlfn|_xlws)\.([A-Z0-9_.]+)\s*\(/gi, (full, fnName: string) => {
    const upper = fnName.toUpperCase();
    if (SUPPORTED_FUNCTIONS_SET.has(upper)) {
      return `${upper}(`;
    }
    return full;
  });

  return f;
}

export function diagnoseCellMismatch(params: {
  formula: string;
  expectedValue: string | number | boolean | null;
  calculatedValue: string | number | boolean | null;
  isInconsistentColumn?: boolean;
  unsupportedFunctions?: string[];
}): { diagnosedCause: string; suggestedRule: string } {
  const {
    formula,
    expectedValue,
    calculatedValue,
    isInconsistentColumn = false,
    unsupportedFunctions = [],
  } = params;

  const unsup =
    unsupportedFunctions.length > 0 ? unsupportedFunctions : detectUnsupportedFunctions(formula);
  if (unsup.length > 0) {
    return {
      diagnosedCause: `Dùng hàm/cú pháp chưa hỗ trợ trên trình duyệt: ${unsup.join(', ')}`,
      suggestedRule: `Chuyển hàm ${unsup.join(', ')} trong file mẫu sang hàm tương đương (INDEX/MATCH, SUMIFS, IF) hoặc đánh dấu kiểm tra tay cột này.`,
    };
  }

  if (isInconsistentColumn) {
    return {
      diagnosedCause: 'Công thức ở dòng này lệch quy luật dòng đầu tiên (hoặc có giá trị nhập tay)',
      suggestedRule: 'Kiểm tra lại các dòng ngoại lệ ở cột này trong file mẫu để đồng nhất công thức.',
    };
  }

  const calcStr = String(calculatedValue ?? '').trim().toUpperCase();
  const upperFormula = stripStringLiterals(formula).toUpperCase();

  if (calcStr === '#NAME?') {
    const hasExternalRef = /\[[^\]]+\]/.test(stripStringLiterals(formula));
    if (hasExternalRef) {
      return {
        diagnosedCause: 'Lỗi #NAME? — công thức có tham chiếu tới file Excel bên ngoài',
        suggestedRule: 'Kiểm tra và thay thế liên kết tới file Excel ngoài bằng dữ liệu nội bộ trong cùng file.',
      };
    }
    return {
      diagnosedCause: 'Lỗi #NAME? — tên hàm, Vùng đặt tên (Named Range) hoặc phạm vi ô chưa nhận diện',
      suggestedRule: 'Kiểm tra lại tên hàm Excel, định nghĩa trong Name Manager hoặc phạm vi dòng/cột của công thức.',
    };
  }
  if (calcStr === '#N/A') {
    return {
      diagnosedCause: 'Lỗi #N/A — không tìm thấy khóa khớp trong bảng giá/tuyến/phân vùng',
      suggestedRule: 'Kiểm tra khoảng trắng thừa, viết hoa/thường, dấu tiếng Việt hoặc dữ liệu số vs chữ ở khóa tra cứu.',
    };
  }
  if (calcStr === '#VALUE!') {
    return {
      diagnosedCause: 'Lỗi #VALUE! — sai kiểu dữ liệu (chữ vs số) hoặc phép toán mảng chưa hợp lệ',
      suggestedRule: 'Kiểm tra cột dữ liệu đầu vào có lẫn ký tự chữ/khoảng trắng trong ô số hoặc phạm vi mảng không cùng kích thước.',
    };
  }
  if (calcStr === '#REF!' || calcStr === '#DIV/0!' || calcStr === '#ERROR!') {
    return {
      diagnosedCause: `Lỗi công thức ${calcStr} khi thực thi trong bảng tính`,
      suggestedRule: 'Kiểm tra phạm vi tham chiếu sheet/ô hoặc mẫu số bằng 0.',
    };
  }

  if (
    (upperFormula.includes('IFERROR(') || upperFormula.includes('IFNA(')) &&
    expectedValue !== calculatedValue
  ) {
    return {
      diagnosedCause:
        'Hàm IFERROR/IFNA đang bắt lỗi tra cứu bên trong và trả về giá trị dự phòng khác file gốc',
      suggestedRule:
        'Kiểm tra biểu thức tra cứu bên trong IFERROR (cùng kiểu số/chữ, định dạng ngày tháng, bảng tham chiếu).',
    };
  }

  if (
    (upperFormula.includes('INDEX(') && upperFormula.includes('MATCH(')) ||
    upperFormula.includes('SUMPRODUCT(')
  ) {
    return {
      diagnosedCause:
        'Công thức tra cứu nhiều điều kiện (INDEX/MATCH mảng hoặc SUMPRODUCT) ra kết quả khác file gốc',
      suggestedRule:
        'Kiểm tra kiểu dữ liệu từng điều kiện so khớp (số vs text, ngày tháng, khoảng trắng) và các vùng tham chiếu cố định $.',
    };
  }

  if (
    upperFormula.includes('SUMIFS(') ||
    upperFormula.includes('COUNTIFS(') ||
    upperFormula.includes('SUMIF(') ||
    upperFormula.includes('COUNTIF(')
  ) {
    return {
      diagnosedCause:
        'Hàm tổng hợp có điều kiện (SUMIFS/COUNTIFS) khớp số dòng khác file gốc',
      suggestedRule:
        'Kiểm tra điều kiện lọc ngày tháng, ký tự đặc biệt (*, ?) hoặc dữ liệu trống trong vùng điều kiện.',
    };
  }

  if (
    typeof expectedValue === 'number' &&
    typeof calculatedValue === 'number' &&
    Math.abs(expectedValue - calculatedValue) < 1
  ) {
    return {
      diagnosedCause: 'Chênh lệch nhỏ do làm tròn số thập phân',
      suggestedRule: 'Bổ sung hoặc kiểm tra lại hàm ROUND trong công thức gốc.',
    };
  }

  if (isDashOrEmptyValue(expectedValue) && typeof calculatedValue === 'number' && calculatedValue !== 0) {
    return {
      diagnosedCause: 'Kết quả gốc trong file hiển thị "-" / trống (hiểu là 0), nhưng app tính ra khác 0',
      suggestedRule: 'Kiểm tra điều kiện lọc hoặc khóa tra cứu dòng này xem vì sao file gốc ra 0.',
    };
  }

  return {
    diagnosedCause: 'Giá trị tính ra khác với giá trị lưu trong file gốc',
    suggestedRule: 'Đối chiếu từng ô tham chiếu đầu vào của công thức và kiểm tra bảng giá tham chiếu.',
  };
}

export function explainFormulaInVietnamese(
  formula: string,
  colHeader: string,
  refSheets: string[]
): string {
  const funcs = extractFunctionNames(formula).map((f) =>
    f.startsWith('_XLFN.') ? f.slice(6) : f
  );
  const funcSet = new Set(funcs);
  const parts: string[] = [];

  if (funcSet.has('VLOOKUP') || funcSet.has('HLOOKUP')) {
    parts.push('Tra cứu bảng giá/tuyến (VLOOKUP/HLOOKUP)');
  }
  if (funcSet.has('INDEX') && funcSet.has('MATCH')) {
    parts.push('Tra cứu 2 chiều/nhiều điều kiện (INDEX/MATCH)');
  } else if (funcSet.has('MATCH')) {
    parts.push('Tìm vị trí khớp (MATCH)');
  }
  if (funcSet.has('XLOOKUP')) {
    parts.push('Tra cứu mở rộng (XLOOKUP — cần lưu ý hỗ trợ)');
  }
  if (funcSet.has('SUMIF') || funcSet.has('SUMIFS')) {
    parts.push('Cộng tổng theo điều kiện (SUMIF/SUMIFS)');
  }
  if (funcSet.has('COUNTIF') || funcSet.has('COUNTIFS')) {
    parts.push('Đếm số dòng theo điều kiện (COUNTIF/COUNTIFS)');
  }
  if (funcSet.has('IF') || funcSet.has('IFS')) {
    parts.push('Rẽ nhánh theo điều kiện logic (IF/IFS)');
  }
  if (funcSet.has('IFERROR') || funcSet.has('IFNA')) {
    parts.push('Bắt lỗi và trả giá trị dự phòng (IFERROR/IFNA)');
  }
  if (funcSet.has('ROUND') || funcSet.has('ROUNDUP') || funcSet.has('ROUNDDOWN')) {
    parts.push('Làm tròn số theo quy tắc (ROUND)');
  }
  if (funcSet.has('SUM') || funcSet.has('SUMPRODUCT')) {
    parts.push('Tính tổng/tích vô hướng (SUM/SUMPRODUCT)');
  }
  if (funcSet.has('MAX') || funcSet.has('MIN') || funcSet.has('MAXIFS') || funcSet.has('MINIFS')) {
    parts.push('Lấy giá trị lớn nhất/nhỏ nhất (MAX/MIN)');
  }
  if (funcSet.has('LEFT') || funcSet.has('RIGHT') || funcSet.has('MID') || funcSet.has('TRIM') || funcSet.has('CONCATENATE')) {
    parts.push('Xử lý/ghép chuỗi ký tự');
  }

  if (parts.length === 0) {
    if (/[+\-*/]/.test(stripStringLiterals(formula))) {
      parts.push('Tính toán biểu thức số học từ các cột dữ liệu');
    } else {
      parts.push('Tham chiếu trực tiếp giá trị từ ô khác');
    }
  }

  const sheetNote =
    refSheets.length > 0
      ? ` Tham chiếu sheet: ${refSheets.join(', ')}.`
      : ' Tính trực tiếp trên sheet hiện tại.';

  const label = colHeader ? `Cột "${colHeader}": ` : '';
  return `${label}${parts.join('; ')}.${sheetNote}`;
}

export function formatViNumber(value: unknown): string {
  if (value === null || value === undefined || value === '') return '—';
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return String(value);
    return new Intl.NumberFormat('vi-VN', {
      maximumFractionDigits: 4,
    }).format(value);
  }
  return String(value);
}
