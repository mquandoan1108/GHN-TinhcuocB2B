import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import type {
  BatchCustomerResult,
  BatchExportProgress,
  BatchExportSummary,
  BatchZipLayout,
  BkPreviewCell,
  BkSummaryMetrics,
  BkTemplateMeta,
  ColumnMappingItem,
  ConfirmedDiscrepancyRule,
  CustomerProfile,
  DiagnosticGroupSummary,
  ErrorLogEntry,
  ExportAuditReport,
  ExportErrorCell,
  FeeColumnTotal,
  OverviewCustomerRevenueItem,
  OverviewRawAnalyticsSession,
  RawCustomerGroup,
  SelfTestMismatch,
  SelfTestResult,
  SplitRule,
} from '../types/domain';
import {
  createEvaluatedEngine,
  extractNamedExpressionsFromWorkbook,
  isCellValueMatch,
  worksheetToHfGrid,
  type HfSheetInput,
} from './formulaEngine';
import {
  colIndexToLetter,
  detectUnsupportedFunctions,
  diagnoseCellMismatch,
  extractDisplayText,
  extractPrimitiveValue,
  formatViNumber,
  INVALID_FILENAME_CHARS_REGEX,
  isDashOrEmptyValue,
  isExcelErrorValue,
  resolveWorksheetFormulas,
  shiftFormula,
  stripLeadingEquals,
} from './formulaUtils';
import { base64ToArrayBuffer, splitMkhAndName } from './excelLearn';
import { doesMismatchMatchConfirmedRule } from './confirmedRules';
import {
  loadFullRawSheetData,
  loadRawPreviewTable,
  rawPrimitiveToDisplayText,
  rawPrimitiveToExcelValue,
  type RawCellPrimitive,
} from './rawWorkbookLoader';

export interface RawWorkbookPreview {
  fileName: string;
  sheetNames: string[];
  selectedSheet: string;
  detectedHeaderRow: number;
  detectedDataStartRow: number;
  estimatedTotalRows: number;
  maxCol: number;
  previewRows: { rowNumber: number; cells: string[] }[];
  headerCandidates: {
    colIndex: number;
    colLetter: string;
    headerName: string;
    sampleValues: string[];
  }[];
}

function detectRawHeaderRowFromRows(rows: RawCellPrimitive[][], maxColLimit: number): number {
  let bestRow = 1;
  let bestScore = -1;
  const maxScan = Math.min(rows.length, 40);
  const maxCol = Math.min(60, Math.max(41, maxColLimit));

  for (let r = 1; r <= maxScan; r++) {
    const rowArr = rows[r - 1];
    if (!rowArr || rowArr.length === 0) continue;
    let nonEmpty = 0;
    const colLim = Math.min(maxCol, rowArr.length);
    for (let c = 0; c < colLim; c++) {
      if (rawPrimitiveToDisplayText(rowArr[c]).trim()) {
        nonEmpty++;
      }
    }
    if (nonEmpty >= 3 && nonEmpty > bestScore) {
      bestScore = nonEmpty;
      bestRow = r;
    }
  }
  return bestRow;
}

function buildHeaderCandidatesFromRows(
  rows: RawCellPrimitive[][],
  headerRow: number,
  dataStartRow: number,
  maxCol = 41
) {
  const headerArr = rows[headerRow - 1] ?? [];
  const candidates: RawWorkbookPreview['headerCandidates'] = [];

  for (let c = 1; c <= maxCol; c++) {
    const headerName = rawPrimitiveToDisplayText(headerArr[c - 1]).trim();
    const samples: string[] = [];
    for (let sr = dataStartRow; sr < dataStartRow + 4 && sr <= rows.length; sr++) {
      const val = rawPrimitiveToDisplayText(rows[sr - 1]?.[c - 1]).trim();
      if (val) samples.push(val);
    }
    candidates.push({
      colIndex: c,
      colLetter: colIndexToLetter(c),
      headerName: headerName || `(Cột ${colIndexToLetter(c)} trống)`,
      sampleValues: samples,
    });
  }

  return candidates;
}

export async function inspectRawWorkbook(
  buffer: ArrayBuffer,
  fileName: string,
  overrideSheet?: string,
  overrideHeaderRow?: number,
  overrideDataStartRow?: number
): Promise<RawWorkbookPreview> {
  const previewLimit = Math.max(40, (overrideDataStartRow ?? 1) + 12);
  const table = await loadRawPreviewTable(buffer, fileName, overrideSheet, previewLimit);

  const sheetNames = table.sheetNames;
  if (sheetNames.length === 0) {
    throw new Error('File raw không có sheet nào.');
  }

  const selectedSheet = table.selectedSheet;
  const maxCol = Math.max(41, table.maxCol);
  const detectedHeaderRow =
    overrideHeaderRow ?? detectRawHeaderRowFromRows(table.rows, maxCol);
  const detectedDataStartRow = overrideDataStartRow ?? detectedHeaderRow + 1;

  const previewRows: RawWorkbookPreview['previewRows'] = [];
  const maxPreview = Math.min(
    table.rows.length,
    Math.max(18, detectedDataStartRow + 3)
  );
  const previewColLimit = Math.min(maxCol, 41);
  for (let r = 1; r <= maxPreview; r++) {
    const rowArr = table.rows[r - 1] ?? [];
    const cells: string[] = [];
    for (let c = 0; c < previewColLimit; c++) {
      cells.push(rawPrimitiveToDisplayText(rowArr[c]).trim());
    }
    previewRows.push({ rowNumber: r, cells });
  }

  const headerCandidates = buildHeaderCandidatesFromRows(
    table.rows,
    detectedHeaderRow,
    detectedDataStartRow,
    maxCol
  );

  return {
    fileName,
    sheetNames,
    selectedSheet,
    detectedHeaderRow,
    detectedDataStartRow,
    estimatedTotalRows: table.estimatedTotalRows,
    maxCol,
    previewRows,
    headerCandidates,
  };
}

export async function extractRawCustomers(
  buffer: ArrayBuffer,
  sheetName: string,
  dataStartRow: number,
  mkhColIndex: number,
  nameColIndex: number,
  splitRule: SplitRule,
  fileName?: string
): Promise<{
  customers: RawCustomerGroup[];
  emptyMkhRowCount: number;
  splitFailedRowCount: number;
  multiNameWarnings: string[];
}> {
  const sheetData = await loadFullRawSheetData(buffer, sheetName, fileName ?? '');
  if (sheetData.rowCount === 0) {
    throw new Error(`Sheet "${sheetName}" không đọc được dòng dữ liệu nào.`);
  }

  const groups = new Map<
    string,
    { mkh: string; names: Set<string>; primaryName: string; rowIndices: number[] }
  >();
  let emptyMkhRowCount = 0;
  let splitFailedRowCount = 0;

  for (let r = dataStartRow; r <= sheetData.rowCount; r++) {
    const rowArr = sheetData.rows[r - 1];
    if (!rowArr || rowArr.length === 0) continue;

    const mkhRaw = rawPrimitiveToDisplayText(rowArr[mkhColIndex - 1]);
    const nameRaw = rawPrimitiveToDisplayText(rowArr[nameColIndex - 1]);
    const hasQuickValue = mkhRaw.trim() !== '' || nameRaw.trim() !== '';
    if (!hasQuickValue) {
      let hasAnyValue = false;
      for (let c = 0; c < rowArr.length; c++) {
        if (rawPrimitiveToDisplayText(rowArr[c]).trim() !== '') {
          hasAnyValue = true;
          break;
        }
      }
      if (!hasAnyValue) continue;
    }

    const parsed = splitMkhAndName(mkhRaw, nameRaw, splitRule);

    if (parsed.splitFailed) splitFailedRowCount++;
    if (!parsed.mkh) {
      emptyMkhRowCount++;
      continue;
    }

    const existing = groups.get(parsed.mkh);
    if (!existing) {
      const nameSet = new Set<string>();
      if (parsed.name) nameSet.add(parsed.name);
      groups.set(parsed.mkh, {
        mkh: parsed.mkh,
        names: nameSet,
        primaryName: parsed.name || parsed.mkh,
        rowIndices: [r],
      });
    } else {
      if (parsed.name) existing.names.add(parsed.name);
      existing.rowIndices.push(r);
    }
  }

  const multiNameWarnings: string[] = [];
  const customers: RawCustomerGroup[] = [];

  for (const g of groups.values()) {
    const allNamesFound = Array.from(g.names);
    if (allNamesFound.length > 1) {
      multiNameWarnings.push(
        `Trong file raw, MKH "${g.mkh}" xuất hiện với ${allNamesFound.length} tên khác nhau: ${allNamesFound.join(' | ')}.`
      );
    }
    customers.push({
      mkh: g.mkh,
      customerName: g.primaryName,
      allNamesFound,
      rowIndices: g.rowIndices,
      rowCount: g.rowIndices.length,
    });
  }

  customers.sort((a, b) => a.mkh.localeCompare(b.mkh, 'vi'));

  return {
    customers,
    emptyMkhRowCount,
    splitFailedRowCount,
    multiNameWarnings,
  };
}

export function buildColumnMapping(
  profileRawHeaders: string[],
  rawHeaders: string[]
): { hasMismatch: boolean; items: ColumnMappingItem[] } {
  let hasMismatch = false;
  const items: ColumnMappingItem[] = [];

  const normalizedRawMap = new Map<string, number>();
  rawHeaders.forEach((h, idx) => {
    const key = h.trim().toLowerCase();
    if (key && !normalizedRawMap.has(key)) {
      normalizedRawMap.set(key, idx + 1);
    }
  });

  for (let i = 0; i < 41; i++) {
    const learnedHeader = (profileRawHeaders[i] ?? '').trim();
    const learnedColIndex = i + 1;
    const learnedColLetter = colIndexToLetter(learnedColIndex);
    const samePosRaw = (rawHeaders[i] ?? '').trim();

    if (!learnedHeader) {
      items.push({
        learnedColIndex,
        learnedColLetter,
        learnedHeader: '',
        rawColIndex: samePosRaw ? learnedColIndex : null,
        rawHeader: samePosRaw || null,
        status: 'exact',
      });
      continue;
    }

    if (samePosRaw.toLowerCase() === learnedHeader.toLowerCase()) {
      items.push({
        learnedColIndex,
        learnedColLetter,
        learnedHeader,
        rawColIndex: learnedColIndex,
        rawHeader: samePosRaw,
        status: 'exact',
      });
    } else {
      hasMismatch = true;
      const suggestedCol = normalizedRawMap.get(learnedHeader.toLowerCase()) ?? null;
      items.push({
        learnedColIndex,
        learnedColLetter,
        learnedHeader,
        rawColIndex: suggestedCol,
        rawHeader: suggestedCol ? rawHeaders[suggestedCol - 1] : null,
        status: suggestedCol ? 'mapped' : 'missing',
      });
    }
  }

  return { hasMismatch, items };
}

function cloneStyle<T>(obj: T): T {
  return obj ? (JSON.parse(JSON.stringify(obj)) as T) : obj;
}

function cloneCellValueForExcelWrite(val: ExcelJS.CellValue): ExcelJS.CellValue {
  if (val === null || val === undefined) return null;
  if (val instanceof Date) return new Date(val.getTime());
  if (typeof val !== 'object') return val;
  if ('formula' in val || 'sharedFormula' in val) {
    const fObj = val as { result?: ExcelJS.CellValue };
    return cloneCellValueForExcelWrite(fObj.result ?? null);
  }
  return JSON.parse(JSON.stringify(val)) as ExcelJS.CellValue;
}

/**
 * Adjusts detail rows in BK when BK has trip-level detail rows referencing DATA BI.
 * Preserves styling, row heights, merges, and shifts footer summary rows & formulas below detail block.
 */
function adjustBkDetailRows(
  bkWs: ExcelJS.Worksheet,
  bkMeta: BkTemplateMeta,
  newRowCount: number
) {
  if (
    bkMeta.mode === 'summary' ||
    !bkMeta.detailStartRow ||
    !bkMeta.detailTemplateRowCount ||
    !bkMeta.detailRowFormulas ||
    bkMeta.detailRowFormulas.length === 0
  ) {
    return;
  }

  const startRow = bkMeta.detailStartRow;
  const oldCount = bkMeta.detailTemplateRowCount;
  const delta = newRowCount - oldCount;
  if (delta === 0) return;

  const resolvedBk = resolveWorksheetFormulas(bkWs);
  const maxCol = Math.max(bkWs.columnCount || 1, 50);
  const oldEndRow = startRow + oldCount - 1;
  const origRowCount = bkWs.rowCount;

  // Snapshot footer rows (below oldEndRow)
  interface CellSnap {
    col: number;
    value: ExcelJS.CellValue;
    formula?: string;
    style: Partial<ExcelJS.Style>;
  }
  const footerRows: {
    oldRow: number;
    height?: number;
    cells: CellSnap[];
  }[] = [];

  for (let r = oldEndRow + 1; r <= origRowCount; r++) {
    const row = bkWs.getRow(r);
    const cells: CellSnap[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      const f = resolvedBk.get(`${r}:${c}`);
      cells.push({
        col: c,
        value: cell.value,
        formula: f,
        style: cloneStyle(cell.style),
      });
    }
    footerRows.push({ oldRow: r, height: row.height, cells });
  }

  // Snapshot template detail row styles (row `startRow`)
  const templateRow = bkWs.getRow(startRow);
  const templateHeight = templateRow.height;
  const templateColStyles: Partial<ExcelJS.Style>[] = [];
  const templateStaticValues: ExcelJS.CellValue[] = [];
  const detailFormulaMap = new Map<number, string>();
  for (const df of bkMeta.detailRowFormulas) {
    detailFormulaMap.set(df.colIndex, df.formula);
  }

  for (let c = 1; c <= maxCol; c++) {
    const cell = templateRow.getCell(c);
    templateColStyles[c] = cloneStyle(cell.style);
    templateStaticValues[c] = detailFormulaMap.has(c)
      ? null
      : cloneCellValueForExcelWrite(cell.value);
  }

  // Snapshot and clear existing merges from startRow downward
  const mergesRaw: string[] = Array.isArray(bkWs.model?.merges)
    ? [...bkWs.model.merges]
    : [];
  const shiftedMerges: string[] = [];
  for (const m of mergesRaw) {
    const parts = m.split(':');
    if (parts.length !== 2) continue;
    const tl = parts[0].match(/^([A-Z]+)(\d+)$/i);
    const br = parts[1].match(/^([A-Z]+)(\d+)$/i);
    if (!tl || !br) continue;
    const r1 = parseInt(tl[2], 10);
    const r2 = parseInt(br[2], 10);

    try {
      bkWs.unMergeCells(m);
    } catch {
      // ignore if already unmerged
    }

    if (r2 < startRow) {
      shiftedMerges.push(m);
    } else if (r1 > oldEndRow) {
      shiftedMerges.push(`${tl[1]}${r1 + delta}:${br[1]}${r2 + delta}`);
    }
  }

  // Clear from startRow to max(origRowCount, startRow + newRowCount + footerRows.length)
  const clearEnd = Math.max(origRowCount, startRow + newRowCount + footerRows.length + 5);
  for (let r = startRow; r <= clearEnd; r++) {
    const row = bkWs.getRow(r);
    for (let c = 1; c <= maxCol; c++) {
      row.getCell(c).value = null;
    }
  }

  // Write new detail rows
  for (let i = 0; i < newRowCount; i++) {
    const targetRowNum = startRow + i;
    const row = bkWs.getRow(targetRowNum);
    if (templateHeight) row.height = templateHeight;

    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      if (templateColStyles[c]) {
        cell.style = cloneStyle(templateColStyles[c]);
      }
      const baseFormula = detailFormulaMap.get(c);
      if (baseFormula) {
        const shifted = shiftFormula(baseFormula, i, 0);
        cell.value = { formula: stripLeadingEquals(shifted) };
      } else if (templateStaticValues[c] !== null && templateStaticValues[c] !== undefined) {
        cell.value = cloneCellValueForExcelWrite(templateStaticValues[c]);
      } else {
        cell.value = null;
      }
    }
  }

  // Re-write footer rows shifted by `delta`
  for (const fr of footerRows) {
    const newRowNum = fr.oldRow + delta;
    if (newRowNum < 1) continue;
    const row = bkWs.getRow(newRowNum);
    if (fr.height) row.height = fr.height;

    for (const snap of fr.cells) {
      const cell = row.getCell(snap.col);
      if (snap.style) cell.style = cloneStyle(snap.style);
      if (snap.formula) {
        const shifted = shiftFormula(snap.formula, delta, 0);
        cell.value = { formula: stripLeadingEquals(shifted) };
      } else {
        cell.value = cloneCellValueForExcelWrite(snap.value);
      }
    }
  }

  // Re-apply shifted merges
  for (const m of shiftedMerges) {
    try {
      bkWs.mergeCells(m);
    } catch {
      // ignore invalid merge overlap
    }
  }
}

export async function runStatementCalculation(params: {
  profile: CustomerProfile;
  rawBuffer: ArrayBuffer;
  rawFileName?: string;
  rawSheetName: string;
  rawRowIndices: number[];
  columnMapping: ColumnMappingItem[];
  month: string;
  year: string;
  errorLogs: ErrorLogEntry[];
}): Promise<{
  calculatedWorkbook: ExcelJS.Workbook;
  auditReport: ExportAuditReport;
}> {
  const {
    profile,
    rawBuffer,
    rawFileName,
    rawSheetName,
    rawRowIndices,
    columnMapping,
    month,
    year,
    errorLogs,
  } = params;

  const rawSheetData = await loadFullRawSheetData(rawBuffer, rawSheetName, rawFileName ?? '');
  if (rawSheetData.rowCount === 0) {
    throw new Error(`Không tìm thấy dữ liệu ở sheet "${rawSheetName}" trong file raw.`);
  }

  const outWb = new ExcelJS.Workbook();
  await outWb.xlsx.load(base64ToArrayBuffer(profile.templateWorkbookBase64));

  const dataBiWs = outWb.getWorksheet(profile.dataBiSheetName);
  const bkWs = outWb.getWorksheet(profile.bkSheetName);
  if (!dataBiWs || !bkWs) {
    throw new Error('Hồ sơ mẫu bị thiếu sheet DATA BI hoặc sheet BK.');
  }

  const maxDataBiCol = Math.max(
    41,
    dataBiWs.columnCount || 41,
    ...profile.formulaColumns.map((fc) => fc.colIndex)
  );

  // Snapshot template styles from DATA BI first data row
  const templateRow = dataBiWs.getRow(profile.dataBiStartRow);
  const templateRowHeight = templateRow.height;
  const templateColStyles: Partial<ExcelJS.Style>[] = [];
  for (let c = 1; c <= maxDataBiCol; c++) {
    templateColStyles[c] = cloneStyle(templateRow.getCell(c).style);
  }

  // Clear old DATA BI data rows
  const clearRowsTo = Math.max(
    dataBiWs.rowCount,
    profile.dataBiStartRow + rawRowIndices.length + 10
  );
  for (let r = profile.dataBiStartRow; r <= clearRowsTo; r++) {
    const row = dataBiWs.getRow(r);
    for (let c = 1; c <= maxDataBiCol; c++) {
      row.getCell(c).value = null;
    }
  }

  // Write matched raw rows into A:AO and learned formulas into AP+
  for (let idx = 0; idx < rawRowIndices.length; idx++) {
    const srcRowNum = rawRowIndices[idx];
    const destRowNum = profile.dataBiStartRow + idx;
    const srcRowArr = rawSheetData.rows[srcRowNum - 1];
    const destRow = dataBiWs.getRow(destRowNum);
    if (templateRowHeight) destRow.height = templateRowHeight;

    // A:AO raw columns via column mapping
    for (let c = 1; c <= 41; c++) {
      const destCell = destRow.getCell(c);
      if (templateColStyles[c]) {
        destCell.style = cloneStyle(templateColStyles[c]);
      }
      const mapItem = columnMapping.find((m) => m.learnedColIndex === c);
      if (mapItem && mapItem.rawColIndex !== null && srcRowArr) {
        const srcPrim = srcRowArr[mapItem.rawColIndex - 1];
        destCell.value = rawPrimitiveToExcelValue(srcPrim);
      } else {
        destCell.value = null;
      }
    }

    // AP+ formula columns
    for (const fc of profile.formulaColumns) {
      const destCell = destRow.getCell(fc.colIndex);
      if (templateColStyles[fc.colIndex]) {
        destCell.style = cloneStyle(templateColStyles[fc.colIndex]);
      }
      if (fc.firstRowFormula && fc.firstRowFormula.startsWith('=')) {
        const shifted = shiftFormula(fc.firstRowFormula, idx, 0);
        destCell.value = { formula: stripLeadingEquals(shifted) };
      } else if (fc.firstRowFormula) {
        // Fallback if stored without '='
        const shifted = shiftFormula(fc.firstRowFormula, idx, 0);
        destCell.value = { formula: stripLeadingEquals(shifted) };
      }
    }
  }

  // Adjust BK detail rows if BK uses trip-level detail pattern
  adjustBkDetailRows(bkWs, profile.bkMeta, rawRowIndices.length);

  const date1904 = Boolean((outWb.properties as { date1904?: boolean } | undefined)?.date1904);
  const namedExpressions = extractNamedExpressionsFromWorkbook(outWb);

  // Build HyperFormula sheets across entire workbook
  const hfSheets: HfSheetInput[] = [];
  const resolvedBySheet = new Map<string, Map<string, string>>();

  for (const ws of outWb.worksheets) {
    const resolved = resolveWorksheetFormulas(ws);
    resolvedBySheet.set(ws.name, resolved);
    hfSheets.push({
      name: ws.name,
      grid: worksheetToHfGrid(ws, resolved, date1904),
    });
  }

  const engine = createEvaluatedEngine(hfSheets, {
    namedExpressions,
    date1904,
    calcConfig: profile.calcConfig,
  });

  try {
    // Write calculated results back into ExcelJS cells for DATA BI and BK
    const errorCells: ExportErrorCell[] = [];
    const unmatchedSet = new Set<number>();

    const feeTotalsMap = new Map<number, FeeColumnTotal>();
    for (const fc of profile.formulaColumns) {
      feeTotalsMap.set(fc.colIndex, {
        colIndex: fc.colIndex,
        colLetter: fc.colLetter,
        headerName: fc.headerName,
        numericSum: 0,
        validCount: 0,
        errorCount: 0,
      });
    }

    const dataBiFormulas = resolvedBySheet.get(profile.dataBiSheetName) ?? new Map();
    const endDataBiRow = profile.dataBiStartRow + rawRowIndices.length - 1;

    for (let r = profile.dataBiStartRow; r <= endDataBiRow; r++) {
      const row = dataBiWs.getRow(r);
      const mkhText = extractDisplayText(row.getCell(profile.mkhColIndex).value).trim();

      for (const fc of profile.formulaColumns) {
        const formulaStr = dataBiFormulas.get(`${r}:${fc.colIndex}`);
        if (!formulaStr) continue;

        const errStr = engine.getCellError(profile.dataBiSheetName, r, fc.colIndex);
        const calcVal = engine.getCellValue(profile.dataBiSheetName, r, fc.colIndex);
        const cell = row.getCell(fc.colIndex);
        const feeEntry = feeTotalsMap.get(fc.colIndex)!;

        if (errStr) {
          cell.value = {
            formula: stripLeadingEquals(formulaStr),
            result: { error: errStr } as ExcelJS.CellErrorValue,
          };
          feeEntry.errorCount++;
          const isNa = errStr.toUpperCase() === '#N/A';
          if (isNa) unmatchedSet.add(r);
          const diag = diagnoseCellMismatch({
            formula: formulaStr,
            expectedValue: null,
            calculatedValue: errStr,
            isInconsistentColumn: !fc.isConsistent,
            unsupportedFunctions: fc.unsupportedFunctions,
          });
          errorCells.push({
            sheetName: profile.dataBiSheetName,
            row: r,
            col: fc.colIndex,
            address: `${fc.colLetter}${r}`,
            colHeader: fc.headerName,
            formula: formulaStr,
            errorValue: errStr,
            rowContext: `Dòng ${r} (${mkhText || 'MKH'})`,
            isLookupUnmatched: isNa,
            diagnosedCause: diag.diagnosedCause,
            suggestedRule: diag.suggestedRule,
          });
        } else {
          cell.value = {
            formula: stripLeadingEquals(formulaStr),
            result: calcVal === null ? undefined : calcVal,
          };
          if (typeof calcVal === 'number' && Number.isFinite(calcVal)) {
            feeEntry.numericSum += calcVal;
            feeEntry.validCount++;
          } else if (calcVal !== null && calcVal !== '') {
            feeEntry.validCount++;
          }
        }
      }
    }

    // Evaluate and cache all formula cells in BK
    const bkFormulas = resolvedBySheet.get(profile.bkSheetName) ?? new Map();
    for (const [key, formulaStr] of bkFormulas.entries()) {
      const [rStr, cStr] = key.split(':');
      const r = parseInt(rStr, 10);
      const c = parseInt(cStr, 10);
      const cell = bkWs.getRow(r).getCell(c);
      const errStr = engine.getCellError(profile.bkSheetName, r, c);
      const calcVal = engine.getCellValue(profile.bkSheetName, r, c);

      if (errStr) {
        cell.value = {
          formula: stripLeadingEquals(formulaStr),
          result: { error: errStr } as ExcelJS.CellErrorValue,
        };
        const diag = diagnoseCellMismatch({
          formula: formulaStr,
          expectedValue: null,
          calculatedValue: errStr,
        });
        errorCells.push({
          sheetName: profile.bkSheetName,
          row: r,
          col: c,
          address: `${colIndexToLetter(c)}${r}`,
          colHeader: `BK cột ${colIndexToLetter(c)}`,
          formula: formulaStr,
          errorValue: errStr,
          rowContext: `Sheet BK dòng ${r}`,
          isLookupUnmatched: errStr.toUpperCase() === '#N/A',
          diagnosedCause: diag.diagnosedCause,
          suggestedRule: diag.suggestedRule,
        });
      } else {
        cell.value = {
          formula: stripLeadingEquals(formulaStr),
          result: calcVal === null ? undefined : calcVal,
        };
      }
    }

    // Build BK preview grid
    const bkPreviewRows: BkPreviewCell[][] = [];
    const bkRowCount = Math.min(bkWs.rowCount, 120);
    const bkColCount = Math.min(Math.max(bkWs.columnCount, 1), 50);

    for (let r = 1; r <= bkRowCount; r++) {
      const rowCells: BkPreviewCell[] = [];
      const row = bkWs.getRow(r);
      for (let c = 1; c <= bkColCount; c++) {
        const cell = row.getCell(c);
        const isFormula = bkFormulas.has(`${r}:${c}`);
        const val = isFormula
          ? engine.getCellValue(profile.bkSheetName, r, c)
          : extractPrimitiveValue(cell.value, date1904);
        rowCells.push({
          row: r,
          col: c,
          value: val,
          isFormula,
          isError: isExcelErrorValue(val),
          numFmt: cell.numFmt,
        });
      }
      bkPreviewRows.push(rowCells);
    }

    // Extract small summary box from full BK sheet using exact labels (Tổng Đơn, Cước, VAT, Tổng Cước)
    const bkSummary = extractBkSummaryMetrics(
      bkWs,
      bkFormulas,
      engine,
      profile.bkSheetName,
      date1904
    );

    const unsupportedFormulaWarnings: string[] = [];
    for (const fc of profile.formulaColumns) {
      if (fc.unsupportedFunctions.length > 0) {
        unsupportedFormulaWarnings.push(
          `Cột ${fc.colLetter} (${fc.headerName}) dùng hàm chưa hỗ trợ: ${fc.unsupportedFunctions.join(', ')}.`
        );
      }
    }
    for (const [, fStr] of bkFormulas.entries()) {
      const unsup = detectUnsupportedFunctions(fStr);
      if (unsup.length > 0) {
        unsupportedFormulaWarnings.push(
          `Sheet BK dùng hàm chưa hỗ trợ: ${unsup.join(', ')}.`
        );
        break;
      }
    }

    const bkRangeWarnings =
      rawRowIndices.length > profile.rawRowCountInLearnedFile &&
      profile.bkMeta.fixedRangeWarnings.length > 0
        ? [
            `Số dòng mới (${rawRowIndices.length}) nhiều hơn file mẫu (${profile.rawRowCountInLearnedFile}). ${profile.bkMeta.fixedRangeWarnings[0]}`,
          ]
        : [];

    const relatedErrorLogs = errorLogs.filter(
      (l) => l.mkh.trim().toLowerCase() === profile.mkh.trim().toLowerCase()
    );

    const auditReport: ExportAuditReport = {
      mkh: profile.mkh,
      customerName: profile.customerName,
      month,
      year,
      rowCount: rawRowIndices.length,
      feeTotals: Array.from(feeTotalsMap.values()),
      errorCells,
      unmatchedRowNumbers: Array.from(unmatchedSet).sort((a, b) => a - b),
      unsupportedFormulaWarnings: Array.from(new Set(unsupportedFormulaWarnings)),
      bkRangeWarnings,
      relatedErrorLogs,
      bkPreviewRows,
      bkColCount,
      bkSummary,
    };

    return {
      calculatedWorkbook: outWb,
      auditReport,
    };
  } finally {
    engine.destroy();
  }
}

export async function generateOutputBuffers(
  calculatedWb: ExcelJS.Workbook,
  bkSheetName: string
): Promise<{
  fullWorkbookBuffer: Uint8Array;
  customerBkBuffer: Uint8Array;
}> {
  // File A: Full workbook preserving formulas, reference sheets, and BK
  const fullArrBuf = await calculatedWb.xlsx.writeBuffer();
  const fullWorkbookBuffer = new Uint8Array(fullArrBuf);

  // File B: BK sheet ONLY with all formulas pasted as calculated static values
  const bkSource = calculatedWb.getWorksheet(bkSheetName);
  if (!bkSource) {
    throw new Error(`Không tìm thấy sheet "${bkSheetName}" để tạo file gửi khách.`);
  }

  const clientWb = new ExcelJS.Workbook();
  clientWb.creator = calculatedWb.creator;
  clientWb.created = new Date();

  const clientWs = clientWb.addWorksheet(bkSource.name, {
    properties: bkSource.properties ? cloneStyle(bkSource.properties) : undefined,
    pageSetup: bkSource.pageSetup ? cloneStyle(bkSource.pageSetup) : undefined,
    views: bkSource.views ? cloneStyle(bkSource.views) : undefined,
  });

  // Copy column widths & hidden state
  const maxCol = Math.max(bkSource.columnCount || 1, 1);
  for (let c = 1; c <= maxCol; c++) {
    const srcCol = bkSource.getColumn(c);
    const dstCol = clientWs.getColumn(c);
    if (srcCol.width) dstCol.width = srcCol.width;
    if (srcCol.hidden) dstCol.hidden = srcCol.hidden;
    if (srcCol.style) dstCol.style = cloneStyle(srcCol.style);
  }

  // Copy rows, heights, cell values (PASTE VALUES ONLY — no formulas!), and full cell styles
  bkSource.eachRow({ includeEmpty: true }, (srcRow, rowNumber) => {
    const dstRow = clientWs.getRow(rowNumber);
    if (srcRow.height) dstRow.height = srcRow.height;
    if (srcRow.hidden) dstRow.hidden = srcRow.hidden;

    srcRow.eachCell({ includeEmpty: true }, (srcCell, colNumber) => {
      const dstCell = dstRow.getCell(colNumber);
      if (srcCell.style) {
        dstCell.style = cloneStyle(srcCell.style);
      }

      const v = srcCell.value;
      if (v && typeof v === 'object' && ('formula' in v || 'sharedFormula' in v)) {
        const fObj = v as { result?: ExcelJS.CellValue };
        if (fObj.result === undefined || fObj.result === null) {
          dstCell.value = null;
        } else if (
          typeof fObj.result === 'object' &&
          'error' in fObj.result &&
          typeof fObj.result.error === 'string'
        ) {
          dstCell.value = fObj.result.error;
        } else {
          dstCell.value = cloneCellValueForExcelWrite(fObj.result);
        }
      } else {
        dstCell.value = cloneCellValueForExcelWrite(v);
      }
    });
  });

  // Copy merged cells
  if (Array.isArray(bkSource.model?.merges)) {
    for (const mergeRange of bkSource.model.merges) {
      try {
        clientWs.mergeCells(mergeRange);
      } catch {
        // ignore overlapping duplicate merge
      }
    }
  }

  const clientArrBuf = await clientWb.xlsx.writeBuffer();
  const customerBkBuffer = new Uint8Array(clientArrBuf);

  return {
    fullWorkbookBuffer,
    customerBkBuffer,
  };
}

function extractCleanFormulaSpec(rawFormula: string, dataBiStartRow: number): string | null {
  if (!rawFormula) return null;
  if (rawFormula.startsWith('=')) return rawFormula;
  const legacyMatch = rawFormula.match(/^\(Dòng\s+(\d+):\s*(=[\s\S]+)\)$/);
  if (legacyMatch) {
    const baselineRow = parseInt(legacyMatch[1], 10);
    return shiftFormula(legacyMatch[2], dataBiStartRow - baselineRow, 0);
  }
  return null;
}

export async function runProfileSelfTest(
  profile: CustomerProfile,
  confirmedRules: ConfirmedDiscrepancyRule[] = []
): Promise<SelfTestResult> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(base64ToArrayBuffer(profile.templateWorkbookBase64));

  const dataBiWs = wb.getWorksheet(profile.dataBiSheetName);
  if (!dataBiWs) {
    throw new Error(`Không tìm thấy sheet "${profile.dataBiSheetName}" trong hồ sơ.`);
  }

  // Re-apply learned AP+ formulas across the original rows to simulate real execution
  const endRow = profile.dataBiStartRow + profile.rawRowCountInLearnedFile - 1;
  for (let r = profile.dataBiStartRow; r <= endRow; r++) {
    const idx = r - profile.dataBiStartRow;
    const row = dataBiWs.getRow(r);
    for (const fc of profile.formulaColumns) {
      const cleanBase = extractCleanFormulaSpec(fc.firstRowFormula, profile.dataBiStartRow);
      if (cleanBase) {
        const shifted = shiftFormula(cleanBase, idx, 0);
        row.getCell(fc.colIndex).value = { formula: stripLeadingEquals(shifted) };
      }
    }
  }

  const date1904 = Boolean((wb.properties as { date1904?: boolean } | undefined)?.date1904);
  const namedExpressions = extractNamedExpressionsFromWorkbook(wb);

  const hfSheets: HfSheetInput[] = [];
  for (const ws of wb.worksheets) {
    const resolved = resolveWorksheetFormulas(ws);
    hfSheets.push({
      name: ws.name,
      grid: worksheetToHfGrid(ws, resolved, date1904),
    });
  }

  const engine = createEvaluatedEngine(hfSheets, {
    namedExpressions,
    date1904,
    calcConfig: profile.calcConfig,
  });

  const unsupportedSet = new Set<string>();
  const fcByCol = new Map(profile.formulaColumns.map((fc) => [fc.colIndex, fc]));
  for (const fc of profile.formulaColumns) {
    fc.unsupportedFunctions.forEach((fn) => unsupportedSet.add(fn));
  }

  const mismatches: SelfTestMismatch[] = [];
  let matchedCount = 0;
  let confirmedMatchCount = 0;

  try {
    for (const snap of profile.selfTestSnapshots) {
      const calcVal = engine.getCellValue(snap.sheetName, snap.row, snap.col);
      const expVal = snap.expectedValue;
      const isMatch = isCellValueMatch(expVal, calcVal);

      if (isMatch) {
        matchedCount++;
      } else {
        const fc = snap.sheetName === profile.dataBiSheetName ? fcByCol.get(snap.col) : undefined;
        const isInconsistentRow = Boolean(
          fc && fc.inconsistentRows.some((ir) => ir.rowNumber === snap.row)
        );
        const diag = diagnoseCellMismatch({
          formula: snap.formula,
          expectedValue: expVal,
          calculatedValue: calcVal,
          isInconsistentColumn: isInconsistentRow,
          unsupportedFunctions: fc?.unsupportedFunctions ?? [],
        });

        const candidateMismatch: SelfTestMismatch = {
          sheetName: snap.sheetName,
          address: snap.address,
          row: snap.row,
          col: snap.col,
          colHeader: fc?.headerName ?? `${snap.sheetName} (${colIndexToLetter(snap.col)})`,
          formula: snap.formula,
          expectedValue: expVal,
          calculatedValue: calcVal,
          diagnosedCause: diag.diagnosedCause,
          suggestedRule: diag.suggestedRule,
        };

        if (doesMismatchMatchConfirmedRule(candidateMismatch, confirmedRules)) {
          matchedCount++;
          confirmedMatchCount++;
        } else {
          mismatches.push(candidateMismatch);
        }
      }
    }

    // Group mismatches by sheet + column + diagnosed cause for batch logging
    const groupMap = new Map<string, DiagnosticGroupSummary>();
    for (const m of mismatches) {
      const colLetter = colIndexToLetter(m.col);
      const rawHeader = m.colHeader || colLetter;
      const colLabel = m.colHeader ? `${colLetter} - ${m.colHeader}` : colLetter;
      const groupKey = `${m.sheetName}::${colLetter}::${m.diagnosedCause}`;
      const existing = groupMap.get(groupKey);
      if (existing) {
        existing.count++;
      } else {
        groupMap.set(groupKey, {
          groupKey,
          sheetName: m.sheetName,
          colLetter,
          colHeader: rawHeader,
          colLabel,
          count: 1,
          sampleAddress: m.address,
          sampleCalculated: formatViNumber(m.calculatedValue),
          sampleExpected: isDashOrEmptyValue(m.expectedValue)
            ? `0 (gốc: ${String(m.expectedValue ?? '').trim() || '—'})`
            : formatViNumber(m.expectedValue),
          diagnosedCause: m.diagnosedCause,
          suggestedRule: m.suggestedRule,
        });
      }
    }

    return {
      mkh: profile.mkh,
      customerName: profile.customerName,
      runAt: new Date().toISOString(),
      totalChecked: profile.selfTestSnapshots.length,
      matchedCount,
      mismatchedCount: mismatches.length,
      confirmedMatchCount,
      unsupportedFunctions: Array.from(unsupportedSet),
      mismatches,
      diagnosticGroups: Array.from(groupMap.values()).sort((a, b) => b.count - a.count),
    };
  } finally {
    engine.destroy();
  }
}

export function sanitizeFilenameSegment(text: string): string {
  const regex = new RegExp(INVALID_FILENAME_CHARS_REGEX.source, 'g');
  return text
    .replace(regex, '-')
    .replace(/[\s]+/g, ' ')
    .replace(/^[.\s]+|[.\s]+$/g, '') || 'Khach_hang';
}

export function computeBatchCoverage(
  profiles: CustomerProfile[],
  rawCustomers: RawCustomerGroup[]
): {
  matchedPairs: { profile: CustomerProfile; rawCustomer: RawCustomerGroup }[];
  zeroRowProfiles: { mkh: string; customerName: string }[];
  unlearnedCustomers: { mkh: string; customerName: string; rowCount: number }[];
} {
  const rawByMkh = new Map<string, RawCustomerGroup>();
  for (const rc of rawCustomers) {
    const key = rc.mkh.trim().toLowerCase();
    if (key && !rawByMkh.has(key)) {
      rawByMkh.set(key, rc);
    }
  }

  const profileByMkh = new Map<string, CustomerProfile>();
  for (const p of profiles) {
    const key = p.mkh.trim().toLowerCase();
    if (key && !profileByMkh.has(key)) {
      profileByMkh.set(key, p);
    }
  }

  const matchedPairs: { profile: CustomerProfile; rawCustomer: RawCustomerGroup }[] = [];
  const zeroRowProfiles: { mkh: string; customerName: string }[] = [];

  for (const p of profiles) {
    const key = p.mkh.trim().toLowerCase();
    const rawCustomer = rawByMkh.get(key);
    if (rawCustomer && rawCustomer.rowCount > 0) {
      matchedPairs.push({ profile: p, rawCustomer });
    } else {
      zeroRowProfiles.push({ mkh: p.mkh, customerName: p.customerName });
    }
  }

  const unlearnedCustomers: { mkh: string; customerName: string; rowCount: number }[] = [];
  for (const rc of rawCustomers) {
    const key = rc.mkh.trim().toLowerCase();
    if (!profileByMkh.has(key)) {
      unlearnedCustomers.push({
        mkh: rc.mkh,
        customerName: rc.customerName,
        rowCount: rc.rowCount,
      });
    }
  }

  matchedPairs.sort((a, b) => a.profile.mkh.localeCompare(b.profile.mkh, 'vi'));
  zeroRowProfiles.sort((a, b) => a.mkh.localeCompare(b.mkh, 'vi'));
  unlearnedCustomers.sort((a, b) => a.mkh.localeCompare(b.mkh, 'vi'));

  return { matchedPairs, zeroRowProfiles, unlearnedCustomers };
}

export async function runBatchStatementExport(params: {
  profiles: CustomerProfile[];
  rawCustomers: RawCustomerGroup[];
  rawHeaders: string[];
  rawBuffer: ArrayBuffer;
  rawFileName?: string;
  rawSheetName: string;
  month: string;
  year: string;
  zipLayout: BatchZipLayout;
  errorLogs: ErrorLogEntry[];
  zipFileNameOverride?: string;
  onProgress?: (progress: BatchExportProgress) => void;
}): Promise<{
  zipBuffer: Uint8Array;
  summary: BatchExportSummary;
}> {
  const {
    profiles,
    rawCustomers,
    rawHeaders,
    rawBuffer,
    rawFileName,
    rawSheetName,
    month,
    year,
    zipLayout,
    errorLogs,
    zipFileNameOverride,
    onProgress,
  } = params;

  const { matchedPairs, zeroRowProfiles, unlearnedCustomers } = computeBatchCoverage(
    profiles,
    rawCustomers
  );

  // Ensure the raw sheet is loaded once into cache before processing all matched customers
  await loadFullRawSheetData(rawBuffer, rawSheetName, rawFileName ?? '');

  const zip = new JSZip();
  const usedPaths = new Set<string>();
  const processedItems: BatchCustomerResult[] = [];
  let totalFilesInZip = 0;

  const makeUniqueZipPath = (dir: string, filename: string): string => {
    const cleanDir = dir ? `${dir}/` : '';
    let candidate = `${cleanDir}${filename}`;
    if (!usedPaths.has(candidate)) {
      usedPaths.add(candidate);
      return candidate;
    }
    const dotIdx = filename.lastIndexOf('.');
    const stem = dotIdx > 0 ? filename.slice(0, dotIdx) : filename;
    const ext = dotIdx > 0 ? filename.slice(dotIdx) : '';
    let suffix = 2;
    while (usedPaths.has(`${cleanDir}${stem}_${suffix}${ext}`)) {
      suffix++;
    }
    candidate = `${cleanDir}${stem}_${suffix}${ext}`;
    usedPaths.add(candidate);
    return candidate;
  };

  for (let i = 0; i < matchedPairs.length; i++) {
    const { profile, rawCustomer } = matchedPairs[i];
    if (onProgress) {
      onProgress({
        current: i + 1,
        total: matchedPairs.length,
        mkh: profile.mkh,
        customerName: profile.customerName,
      });
    }
    // Yield to UI event loop so progress updates paint smoothly
    await new Promise((r) => setTimeout(r, 0));

    const safePrefix = sanitizeFilenameSegment(`${profile.mkh} - ${profile.customerName}`);
    const fileNameA = `${safePrefix}_Bảng tính_Tháng ${month}_Năm ${year}.xlsx`;
    const fileNameB = `${safePrefix}_Cước vận chuyển_Tháng ${month}_Năm ${year}.xlsx`;

    const differingRawNames = rawCustomer.allNamesFound.filter(
      (n) => n.trim().toLowerCase() !== profile.customerName.trim().toLowerCase()
    );
    const nameMismatchNote =
      differingRawNames.length > 0
        ? `Raw ghi "${differingRawNames.join(' | ')}", hồ sơ lưu "${profile.customerName}".`
        : null;

    const { items: mappingItems } = buildColumnMapping(profile.rawHeaders, rawHeaders);
    const missingMappingCount = mappingItems.filter(
      (item) => item.status === 'missing' && item.learnedHeader.trim() !== ''
    ).length;

    try {
      const { calculatedWorkbook, auditReport } = await runStatementCalculation({
        profile,
        rawBuffer,
        rawFileName,
        rawSheetName,
        rawRowIndices: rawCustomer.rowIndices,
        columnMapping: mappingItems,
        month,
        year,
        errorLogs,
      });

      const { fullWorkbookBuffer, customerBkBuffer } = await generateOutputBuffers(
        calculatedWorkbook,
        profile.bkSheetName
      );

      if (zipLayout === 'by_customer') {
        zip.file(makeUniqueZipPath(safePrefix, fileNameA), fullWorkbookBuffer);
        zip.file(makeUniqueZipPath(safePrefix, fileNameB), customerBkBuffer);
      } else {
        zip.file(makeUniqueZipPath('01_Bang_tinh_File_A', fileNameA), fullWorkbookBuffer);
        zip.file(makeUniqueZipPath('02_Gui_khach_File_B', fileNameB), customerBkBuffer);
      }
      totalFilesInZip += 2;

      const hasErrors =
        auditReport.errorCells.length > 0 || auditReport.unsupportedFormulaWarnings.length > 0;
      const hasWarnings =
        Boolean(nameMismatchNote) ||
        missingMappingCount > 0 ||
        auditReport.bkRangeWarnings.length > 0;

      processedItems.push({
        mkh: profile.mkh,
        customerName: profile.customerName,
        rowCount: rawCustomer.rowCount,
        fileNameA,
        fileNameB,
        status: hasErrors ? 'error' : hasWarnings ? 'warning' : 'clean',
        nameMismatchNote,
        missingMappingCount,
        fatalError: null,
        auditReport,
      });
    } catch (err) {
      processedItems.push({
        mkh: profile.mkh,
        customerName: profile.customerName,
        rowCount: rawCustomer.rowCount,
        fileNameA,
        fileNameB,
        status: 'error',
        nameMismatchNote,
        missingMappingCount,
        fatalError: err instanceof Error ? err.message : 'Lỗi không xác định khi tính bảng kê.',
        auditReport: null,
      });
    }
  }

  const zipBuffer = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  const zipFileName =
    zipFileNameOverride?.trim() || `BangKe_TatCaKhach_Thang_${month}_Nam_${year}.zip`;

  return {
    zipBuffer,
    summary: {
      month,
      year,
      zipFileName,
      zipLayout,
      totalFilesInZip,
      processedItems,
      zeroRowProfiles,
      unlearnedCustomers,
    },
  };
}

export async function exportUnlearnedRawFiles(params: {
  rawBuffer: ArrayBuffer;
  rawFileName?: string;
  rawSheetName: string;
  headerRow: number;
  selectedCustomers: RawCustomerGroup[];
}): Promise<{
  buffer: Uint8Array;
  fileName: string;
  isZip: boolean;
}> {
  const { rawBuffer, rawFileName, rawSheetName, headerRow, selectedCustomers } = params;
  if (selectedCustomers.length === 0) {
    throw new Error('Vui lòng chọn ít nhất 1 khách hàng chưa học để tải dữ liệu raw.');
  }

  const sheetData = await loadFullRawSheetData(rawBuffer, rawSheetName, rawFileName ?? '');
  const headerArr = sheetData.rows[Math.max(0, headerRow - 1)] ?? [];
  const safeSheetName =
    rawSheetName.replace(/[\\/?*[\]:]/g, '_').trim().slice(0, 31) || 'DATA BI';

  const buildCustomerWorkbookBuffer = async (customer: RawCustomerGroup): Promise<Uint8Array> => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet(safeSheetName);

    let maxCols = headerArr.length;
    for (const r of customer.rowIndices) {
      const rowArr = sheetData.rows[r - 1];
      if (rowArr && rowArr.length > maxCols) maxCols = rowArr.length;
    }

    const headerValues: ExcelJS.CellValue[] = new Array(maxCols);
    for (let c = 0; c < maxCols; c++) {
      headerValues[c] = rawPrimitiveToExcelValue(headerArr[c]);
    }
    const hdrRow = ws.addRow(headerValues);
    hdrRow.font = { bold: true };

    for (const r of customer.rowIndices) {
      const rowArr = sheetData.rows[r - 1];
      if (!rowArr) continue;
      const values: ExcelJS.CellValue[] = new Array(maxCols);
      for (let c = 0; c < maxCols; c++) {
        values[c] = rawPrimitiveToExcelValue(rowArr[c]);
      }
      ws.addRow(values);
    }

    const arrayBuf = await wb.xlsx.writeBuffer();
    return new Uint8Array(arrayBuf);
  };

  if (selectedCustomers.length === 1) {
    const c = selectedCustomers[0];
    const buffer = await buildCustomerWorkbookBuffer(c);
    const prefix = sanitizeFilenameSegment(`${c.mkh} - ${c.customerName}`);
    return {
      buffer,
      fileName: `${prefix}_Raw.xlsx`,
      isZip: false,
    };
  }

  const zip = new JSZip();
  const usedNames = new Set<string>();
  for (let i = 0; i < selectedCustomers.length; i++) {
    const c = selectedCustomers[i];
    const buf = await buildCustomerWorkbookBuffer(c);
    const prefix = sanitizeFilenameSegment(`${c.mkh} - ${c.customerName}`);
    let candidate = `${prefix}_Raw.xlsx`;
    if (usedNames.has(candidate)) {
      let suffix = 2;
      while (usedNames.has(`${prefix}_Raw_${suffix}.xlsx`)) suffix++;
      candidate = `${prefix}_Raw_${suffix}.xlsx`;
    }
    usedNames.add(candidate);
    zip.file(candidate, buf);
    if (i % 5 === 4) {
      await new Promise((r) => setTimeout(r, 0));
    }
  }

  const zipBuf = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  return {
    buffer: zipBuf,
    fileName: `Raw_KhachChuaHoc_${selectedCustomers.length}khach.zip`,
    isZip: true,
  };
}

type BkSummaryFieldKey = 'totalOrders' | 'freightFee' | 'vatFee' | 'totalFreight';

const EXACT_BK_SUMMARY_LABEL_MAP: Record<
  string,
  { field: BkSummaryFieldKey; displayLabel: string }
> = {
  'tổng đơn': { field: 'totalOrders', displayLabel: 'Tổng Đơn' },
  'cước': { field: 'freightFee', displayLabel: 'Cước' },
  vat: { field: 'vatFee', displayLabel: 'VAT' },
  'tổng cước': { field: 'totalFreight', displayLabel: 'Tổng Cước' },
};

function normalizeBkSummaryLabel(text: string): string {
  return text
    .trim()
    .replace(/\s+/g, ' ')
    .replace(/[:：]+$/g, '')
    .trim()
    .toLowerCase();
}

function parseNumericSummaryValue(val: string | number | boolean | null): number | null {
  if (typeof val === 'number') {
    return Number.isFinite(val) ? val : null;
  }
  if (typeof val === 'string') {
    const t = val.trim();
    if (!t || isExcelErrorValue(t)) return null;
    const cleaned = t.replace(/\s+/g, '').replace(/(?:đ|vnd|vnđ)$/i, '');
    if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(cleaned)) {
      const n = Number(cleaned.replace(/,/g, ''));
      return Number.isFinite(n) ? n : null;
    }
    if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) {
      const n = Number(cleaned.replace(/\./g, '').replace(',', '.'));
      return Number.isFinite(n) ? n : null;
    }
    if (/^-?\d+([.,]\d+)?$/.test(cleaned)) {
      const n = Number(cleaned.replace(',', '.'));
      return Number.isFinite(n) ? n : null;
    }
  }
  return null;
}

function extractBkSummaryMetrics(
  bkWs: ExcelJS.Worksheet,
  bkFormulas: Map<string, string>,
  engine: ReturnType<typeof createEvaluatedEngine>,
  bkSheetName: string,
  date1904: boolean
): BkSummaryMetrics {
  interface CandidateMatch {
    field: BkSummaryFieldKey;
    displayLabel: string;
    row: number;
    labelCol: number;
    valueCol: number;
    value: number;
  }

  const totalRows = Math.max(bkWs.rowCount || 1, 1);
  const totalCols = Math.max(bkWs.columnCount || 1, 50);
  const candidates: CandidateMatch[] = [];

  for (let r = 1; r <= totalRows; r++) {
    const row = bkWs.getRow(r);
    const rowColLimit = Math.max(totalCols, row.cellCount || 0);
    for (let c = 1; c <= rowColLimit; c++) {
      const cell = row.getCell(c);
      if (cell.isMerged && cell.master && cell.master.address !== cell.address) {
        continue;
      }

      const rawVal = bkFormulas.has(`${r}:${c}`)
        ? engine.getCellValue(bkSheetName, r, c)
        : extractPrimitiveValue(cell.value, date1904);

      if (typeof rawVal !== 'string') continue;
      const normalized = normalizeBkSummaryLabel(rawVal);
      const spec = EXACT_BK_SUMMARY_LABEL_MAP[normalized];
      if (!spec) continue;

      const labelMasterAddr = cell.master?.address ?? cell.address;
      const scanEnd = Math.min(rowColLimit + 6, c + 6);

      for (let cc = c + 1; cc <= scanEnd; cc++) {
        const rightCell = row.getCell(cc);
        if (rightCell.isMerged && rightCell.master?.address === labelMasterAddr) {
          continue;
        }

        const rightVal = bkFormulas.has(`${r}:${cc}`)
          ? engine.getCellValue(bkSheetName, r, cc)
          : extractPrimitiveValue(rightCell.value, date1904);

        if (rightVal === null || rightVal === '') {
          continue;
        }

        const num = parseNumericSummaryValue(rightVal);
        if (num !== null) {
          candidates.push({
            field: spec.field,
            displayLabel: spec.displayLabel,
            row: r,
            labelCol: c,
            valueCol: cc,
            value: num,
          });
        }
        // Stop at the first non-empty right cell whether numeric or non-numeric
        break;
      }
    }
  }

  // Score each candidate by how many distinct summary fields appear in the same vertical box
  const scored = candidates.map((cand) => {
    const distinctNearby = new Set<BkSummaryFieldKey>();
    for (const other of candidates) {
      if (
        Math.abs(other.row - cand.row) <= 8 &&
        Math.abs(other.valueCol - cand.valueCol) <= 2 &&
        Math.abs(other.labelCol - cand.labelCol) <= 2
      ) {
        distinctNearby.add(other.field);
      }
    }
    return { cand, clusterScore: distinctNearby.size };
  });

  const pickBest = (field: BkSummaryFieldKey): CandidateMatch | null => {
    const matches = scored.filter((s) => s.cand.field === field);
    if (matches.length === 0) return null;
    matches.sort((a, b) => {
      if (b.clusterScore !== a.clusterScore) return b.clusterScore - a.clusterScore;
      return b.cand.row - a.cand.row;
    });
    return matches[0].cand;
  };

  const totalOrdersMatch = pickBest('totalOrders');
  const freightFeeMatch = pickBest('freightFee');
  const vatFeeMatch = pickBest('vatFee');
  const totalFreightMatch = pickBest('totalFreight');

  const matchedLabels: string[] = [];
  if (totalOrdersMatch) matchedLabels.push(totalOrdersMatch.displayLabel);
  if (freightFeeMatch) matchedLabels.push(freightFeeMatch.displayLabel);
  if (vatFeeMatch) matchedLabels.push(vatFeeMatch.displayLabel);
  if (totalFreightMatch) matchedLabels.push(totalFreightMatch.displayLabel);

  return {
    totalOrders: totalOrdersMatch ? totalOrdersMatch.value : null,
    freightFee: freightFeeMatch ? freightFeeMatch.value : null,
    vatFee: vatFeeMatch ? vatFeeMatch.value : null,
    totalFreight: totalFreightMatch ? totalFreightMatch.value : null,
    matchedLabels,
  };
}

function isNonFeeAuxiliaryHeader(header: string): boolean {
  const lower = header.trim().toLowerCase();
  if (!lower) return true;
  if (
    /(đơn\s*giá|trọng\s*lượng|khối\s*lượng|quy\s*đổi|tỷ\s*lệ|hệ\s*số|số\s*kiện|khoảng\s*cách|số\s*km|ghi\s*chú|trạng\s*thái|bưu\s*cục|tuyến|vùng|khu\s*vực|mã\s*đơn|mã\s*vùng|ngày\s*gửi|ngày\s*giao|^stt$)/i.test(
      lower
    ) &&
    !/(cước|phí|tiền|doanh\s*thu|vat|thuế|tổng)/i.test(lower)
  ) {
    return true;
  }
  return false;
}

function isSummaryTotalHeader(header: string): boolean {
  const lower = header.trim().toLowerCase();
  return /^(tổng|total|tạm\s*tính|thành\s*tiền|doanh\s*thu)/i.test(lower) ||
    /tổng\s*(cước|tiền|thanh\s*toán|cộng|doanh\s*thu|phí)/i.test(lower);
}

export function classifyCustomerFeeColumns(feeTotals: FeeColumnTotal[]): {
  revenueCol: FeeColumnTotal | null;
  componentFees: FeeColumnTotal[];
  componentFeeTotal: number;
} {
  const monetaryCandidates = feeTotals.filter(
    (ft) => !isNonFeeAuxiliaryHeader(ft.headerName) && (ft.numericSum !== 0 || ft.validCount > 0)
  );
  const pool = monetaryCandidates.length > 0 ? monetaryCandidates : feeTotals;

  let revenueCol: FeeColumnTotal | null = null;
  for (let i = pool.length - 1; i >= 0; i--) {
    if (isSummaryTotalHeader(pool[i].headerName)) {
      revenueCol = pool[i];
      break;
    }
  }
  if (!revenueCol && pool.length > 0) {
    revenueCol = pool[pool.length - 1];
  }

  const subFees = pool.filter(
    (ft) =>
      ft.colIndex !== revenueCol?.colIndex &&
      !isSummaryTotalHeader(ft.headerName) &&
      ft.numericSum !== 0
  );

  const componentFees =
    subFees.length > 0
      ? subFees
      : revenueCol && revenueCol.numericSum !== 0
      ? [revenueCol]
      : [];

  const componentFeeTotal = componentFees.reduce((acc, f) => acc + f.numericSum, 0);

  return { revenueCol, componentFees, componentFeeTotal };
}

export async function runOverviewRevenueAnalysis(params: {
  profiles: CustomerProfile[];
  rawCustomers: RawCustomerGroup[];
  rawHeaders: string[];
  rawBuffer: ArrayBuffer;
  rawFileName?: string;
  rawSheetName: string;
  errorLogs: ErrorLogEntry[];
  onProgress?: (progress: BatchExportProgress) => void;
}): Promise<OverviewRawAnalyticsSession> {
  const {
    profiles,
    rawCustomers,
    rawHeaders,
    rawBuffer,
    rawFileName,
    rawSheetName,
    errorLogs,
    onProgress,
  } = params;

  const { matchedPairs, unlearnedCustomers } = computeBatchCoverage(profiles, rawCustomers);
  await loadFullRawSheetData(rawBuffer, rawSheetName, rawFileName ?? '');

  const customerItems: OverviewCustomerRevenueItem[] = [];
  const totalRawRows = rawCustomers.reduce((acc, c) => acc + c.rowCount, 0);

  for (let i = 0; i < matchedPairs.length; i++) {
    const { profile, rawCustomer } = matchedPairs[i];
    if (onProgress) {
      onProgress({
        current: i + 1,
        total: matchedPairs.length,
        mkh: profile.mkh,
        customerName: profile.customerName,
      });
    }
    await new Promise((r) => setTimeout(r, 0));

    const differingRawNames = rawCustomer.allNamesFound.filter(
      (n) => n.trim().toLowerCase() !== profile.customerName.trim().toLowerCase()
    );
    const hasNameMismatch = differingRawNames.length > 0;

    const { items: mappingItems } = buildColumnMapping(profile.rawHeaders, rawHeaders);
    const missingMappingCount = mappingItems.filter(
      (item) => item.status === 'missing' && item.learnedHeader.trim() !== ''
    ).length;

    try {
      const { auditReport } = await runStatementCalculation({
        profile,
        rawBuffer,
        rawFileName,
        rawSheetName,
        rawRowIndices: rawCustomer.rowIndices,
        columnMapping: mappingItems,
        month: '01',
        year: String(new Date().getFullYear()),
        errorLogs,
      });

      const { componentFees, componentFeeTotal } = classifyCustomerFeeColumns(
        auditReport.feeTotals
      );
      const bkSummary = auditReport.bkSummary;
      const bkTotalOrders = bkSummary?.totalOrders ?? null;
      const bkFreightFee = bkSummary?.freightFee ?? null;
      const bkVatFee = bkSummary?.vatFee ?? null;
      const bkTotalFreight = bkSummary?.totalFreight ?? null;
      const bkMatchedLabels = bkSummary?.matchedLabels ?? [];

      customerItems.push({
        mkh: profile.mkh,
        customerName: profile.customerName,
        rowCount: rawCustomer.rowCount,
        revenue: bkTotalFreight ?? 0,
        revenueColHeader:
          bkTotalFreight !== null
            ? 'Tổng Cước (BK)'
            : 'Chưa thấy nhãn Tổng Cước (BK)',
        bkTotalOrders,
        bkFreightFee,
        bkVatFee,
        bkTotalFreight,
        bkMatchedLabels,
        componentFeeTotal,
        feeTotals: auditReport.feeTotals,
        componentFees,
        errorCellCount: auditReport.errorCells.length,
        missingMappingCount,
        hasNameMismatch,
        fatalError: null,
      });
    } catch (err) {
      customerItems.push({
        mkh: profile.mkh,
        customerName: profile.customerName,
        rowCount: rawCustomer.rowCount,
        revenue: 0,
        revenueColHeader: '—',
        bkTotalOrders: null,
        bkFreightFee: null,
        bkVatFee: null,
        bkTotalFreight: null,
        bkMatchedLabels: [],
        componentFeeTotal: 0,
        feeTotals: [],
        componentFees: [],
        errorCellCount: 0,
        missingMappingCount,
        hasNameMismatch,
        fatalError: err instanceof Error ? err.message : 'Lỗi tính công thức từ raw.',
      });
    }
  }

  customerItems.sort((a, b) => b.revenue - a.revenue);

  return {
    fileName: rawFileName || 'Raw Data',
    sheetName: rawSheetName,
    computedAt: new Date().toISOString(),
    totalRawCustomers: rawCustomers.length,
    totalRawRows,
    matchedCustomersCount: matchedPairs.length,
    unlearnedCustomersCount: unlearnedCustomers.length,
    customerItems,
  };
}

