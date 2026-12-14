import type ExcelJS from 'exceljs';
import { DetailedCellError, HyperFormula } from 'hyperformula';
import type { EngineCalcConfig } from '../types/domain';
import {
  extractPrimitiveValue,
  isDashOrEmptyValue,
  isExcelErrorValue,
  sanitizeFormulaForHyperFormula,
} from './formulaUtils';

export type HfCellInput = string | number | boolean | null;

export interface HfSheetInput {
  name: string;
  grid: HfCellInput[][];
}

export interface HfNamedExpressionInput {
  name: string;
  expression: string;
}

export interface EvaluatedSheetEngine {
  getCellValue: (sheetName: string, row1Based: number, col1Based: number) => string | number | boolean | null;
  getCellError: (sheetName: string, row1Based: number, col1Based: number) => string | null;
  destroy: () => void;
}

export const DEFAULT_CALC_CONFIG: EngineCalcConfig = {
  evaluateNullToZero: true,
  useArrayArithmetic: true,
  accentSensitive: true,
  caseSensitive: false,
  useWildcards: true,
  leapYear1900: false,
  precisionRounding: 10,
};

export const CANDIDATE_CALC_CONFIGS: EngineCalcConfig[] = [
  DEFAULT_CALC_CONFIG,
  { ...DEFAULT_CALC_CONFIG, evaluateNullToZero: false },
  { ...DEFAULT_CALC_CONFIG, accentSensitive: false },
  { ...DEFAULT_CALC_CONFIG, evaluateNullToZero: false, accentSensitive: false },
  { ...DEFAULT_CALC_CONFIG, useWildcards: false },
  { ...DEFAULT_CALC_CONFIG, evaluateNullToZero: false, useWildcards: false },
  { ...DEFAULT_CALC_CONFIG, caseSensitive: true },
  { ...DEFAULT_CALC_CONFIG, evaluateNullToZero: false, caseSensitive: true },
  { ...DEFAULT_CALC_CONFIG, useArrayArithmetic: false },
  { ...DEFAULT_CALC_CONFIG, evaluateNullToZero: false, useArrayArithmetic: false },
  { ...DEFAULT_CALC_CONFIG, leapYear1900: true },
  { ...DEFAULT_CALC_CONFIG, precisionRounding: 14 },
  { ...DEFAULT_CALC_CONFIG, evaluateNullToZero: false, precisionRounding: 14 },
];

export function describeCalcConfigVi(cfg: EngineCalcConfig): string {
  const parts: string[] = [
    cfg.evaluateNullToZero ? 'Ô trống quy về 0' : 'Giữ nguyên ô trống',
    cfg.useArrayArithmetic ? 'Bật công thức mảng' : 'Tắt công thức mảng',
    cfg.accentSensitive ? 'Phân biệt dấu tiếng Việt' : 'Không phân biệt dấu',
    cfg.useWildcards ? 'Hỗ trợ đại diện (* ?)' : 'So khớp ký tự thô (không wildcard)',
  ];
  if (cfg.caseSensitive) parts.push('Phân biệt HOA/thường');
  if (cfg.leapYear1900) parts.push('Năm nhuận 1900');
  if (cfg.precisionRounding !== 10) parts.push(`Độ chính xác ${cfg.precisionRounding} số`);
  return parts.join(' · ');
}

export function extractNamedExpressionsFromWorkbook(wb: ExcelJS.Workbook): HfNamedExpressionInput[] {
  const result: HfNamedExpressionInput[] = [];
  const model = wb.definedNames?.model;
  if (!Array.isArray(model)) return result;

  for (const item of model) {
    const name = item?.name?.trim();
    if (!name || name.startsWith('_xlnm.')) continue;
    const ranges = Array.isArray(item.ranges) ? item.ranges : [];
    if (ranges.length !== 1) continue;
    const rangeExpr = ranges[0]?.trim();
    if (!rangeExpr || rangeExpr.includes('[')) continue;
    result.push({
      name,
      expression: rangeExpr.startsWith('=') ? rangeExpr : `=${rangeExpr}`,
    });
  }

  return result;
}

export function createEvaluatedEngine(
  sheets: HfSheetInput[],
  options?: {
    namedExpressions?: HfNamedExpressionInput[];
    date1904?: boolean;
    calcConfig?: Partial<EngineCalcConfig>;
  }
): EvaluatedSheetEngine {
  const sheetObj: Record<string, HfCellInput[][]> = {};

  for (const s of sheets) {
    const sanitizedGrid = s.grid.map((row) =>
      row.map((cell) => {
        if (typeof cell === 'string' && cell.trim().startsWith('=')) {
          return sanitizeFormulaForHyperFormula(cell);
        }
        return cell;
      })
    );
    sheetObj[s.name] = sanitizedGrid;
  }

  const date1904 = Boolean(options?.date1904);
  const cfg: EngineCalcConfig = {
    ...DEFAULT_CALC_CONFIG,
    ...(options?.calcConfig ?? {}),
  };

  const hf = HyperFormula.buildFromSheets(sheetObj, {
    licenseKey: 'gpl-v3',
    maxRows: 1048576,
    maxColumns: 16384,
    precisionRounding: cfg.precisionRounding,
    smartRounding: true,
    useArrayArithmetic: cfg.useArrayArithmetic,
    accentSensitive: cfg.accentSensitive,
    caseSensitive: cfg.caseSensitive,
    useWildcards: cfg.useWildcards,
    useRegularExpressions: false,
    evaluateNullToZero: cfg.evaluateNullToZero,
    leapYear1900: cfg.leapYear1900,
    nullYear: 30,
    nullDate: date1904 ? { year: 1904, month: 1, day: 1 } : { year: 1899, month: 12, day: 30 },
    dateFormats: ['DD/MM/YYYY', 'DD-MM-YYYY', 'YYYY-MM-DD', 'DD/MM/YY'],
  });

  if (options?.namedExpressions && options.namedExpressions.length > 0) {
    for (const ne of options.namedExpressions) {
      try {
        hf.addNamedExpression(ne.name, sanitizeFormulaForHyperFormula(ne.expression));
      } catch {
        // Skip malformed or unsupported named expression without crashing other formulas
      }
    }
  }

  const sheetIdMap = new Map<string, number>();
  for (const s of sheets) {
    const id = hf.getSheetId(s.name);
    if (id !== undefined) {
      sheetIdMap.set(s.name, id);
    }
  }

  return {
    getCellValue(sheetName: string, row1Based: number, col1Based: number) {
      const sheetId = sheetIdMap.get(sheetName);
      if (sheetId === undefined) return null;
      const val = hf.getCellValue({ sheet: sheetId, row: row1Based - 1, col: col1Based - 1 });
      if (val instanceof DetailedCellError) {
        return val.value || `#${val.type}!`;
      }
      if (val === undefined) return null;
      return val as string | number | boolean | null;
    },
    getCellError(sheetName: string, row1Based: number, col1Based: number) {
      const sheetId = sheetIdMap.get(sheetName);
      if (sheetId === undefined) return null;
      const val = hf.getCellValue({ sheet: sheetId, row: row1Based - 1, col: col1Based - 1 });
      if (val instanceof DetailedCellError) {
        return val.value || `#${val.type}!`;
      }
      if (isExcelErrorValue(val)) {
        return String(val);
      }
      return null;
    },
    destroy() {
      hf.destroy();
    },
  };
}

export function worksheetToHfGrid(
  ws: ExcelJS.Worksheet,
  resolvedFormulas: Map<string, string>,
  date1904 = false
): HfCellInput[][] {
  const rowCount = Math.max(ws.rowCount, 1);
  const colCount = Math.max(ws.columnCount, 1);
  const grid: HfCellInput[][] = [];

  for (let r = 1; r <= rowCount; r++) {
    const rowArr: HfCellInput[] = [];
    const row = ws.getRow(r);
    for (let c = 1; c <= colCount; c++) {
      const f = resolvedFormulas.get(`${r}:${c}`);
      if (f) {
        rowArr.push(f);
      } else {
        rowArr.push(extractPrimitiveValue(row.getCell(c).value, date1904));
      }
    }
    grid.push(rowArr);
  }

  return grid;
}

export function isCellValueMatch(
  expVal: string | number | boolean | null,
  calcVal: string | number | boolean | null
): boolean {
  const expZeroEquiv = expVal === 0 || isDashOrEmptyValue(expVal);
  const calcZeroEquiv = calcVal === 0 || isDashOrEmptyValue(calcVal);
  if (expZeroEquiv && calcZeroEquiv) {
    return true;
  }
  if (typeof expVal === 'number' && typeof calcVal === 'number') {
    return Math.abs(expVal - calcVal) <= Math.max(1e-4, Math.abs(expVal) * 1e-9);
  }
  if (typeof expVal === 'boolean' && typeof calcVal === 'boolean') {
    return expVal === calcVal;
  }
  return String(expVal) === String(calcVal);
}
