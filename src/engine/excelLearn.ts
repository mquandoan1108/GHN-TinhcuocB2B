import ExcelJS from 'exceljs';
import type {
  BkDetailRowFormula,
  BkTemplateMeta,
  ConfirmedDiscrepancyRule,
  CustomerProfile,
  EngineCalcConfig,
  FormulaColumnSpec,
  InconsistentRowInfo,
  LearningCalibrationReport,
  SelfTestCellSnapshot,
  SelfTestMismatch,
  SplitRule,
  WorkbookPreview,
} from '../types/domain';
import {
  CANDIDATE_CALC_CONFIGS,
  DEFAULT_CALC_CONFIG,
  createEvaluatedEngine,
  describeCalcConfigVi,
  extractNamedExpressionsFromWorkbook,
  isCellValueMatch,
  worksheetToHfGrid,
  type HfSheetInput,
} from './formulaEngine';
import {
  colIndexToLetter,
  detectUnsupportedFunctions,
  diagnoseCellMismatch,
  ensureLeadingEquals,
  explainFormulaInVietnamese,
  extractDisplayText,
  extractPrimitiveValue,
  extractReferencedSheets,
  normalizeFormulaPattern,
  resolveWorksheetFormulas,
  shiftFormula,
  stripStringLiterals,
} from './formulaUtils';
import { doesMismatchMatchConfirmedRule } from './confirmedRules';

export function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

export function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const binary = atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

export function splitMkhAndName(
  mkhCellText: string,
  nameCellText: string,
  splitRule: SplitRule
): { mkh: string; name: string; splitFailed: boolean } {
  if (splitRule.mode === 'separate') {
    return {
      mkh: mkhCellText.trim(),
      name: nameCellText.trim(),
      splitFailed: false,
    };
  }

  const raw = mkhCellText.trim();
  if (!raw) {
    return { mkh: '', name: '', splitFailed: false };
  }

  const delim = splitRule.delimiter;
  if (!delim) {
    return { mkh: raw, name: '', splitFailed: true };
  }

  const idx =
    splitRule.mkhPosition === 'first' ? raw.indexOf(delim) : raw.lastIndexOf(delim);
  if (idx === -1) {
    return { mkh: raw, name: '', splitFailed: true };
  }

  const left = raw.slice(0, idx).trim();
  const right = raw.slice(idx + delim.length).trim();

  if (splitRule.mkhPosition === 'first') {
    return { mkh: left, name: right, splitFailed: !left || !right };
  }
  return { mkh: right, name: left, splitFailed: !left || !right };
}

function detectHeaderRowInSheet(ws: ExcelJS.Worksheet, maxCol = 41): number {
  let bestRow = 1;
  let bestScore = -1;
  const maxScan = Math.min(25, ws.rowCount || 25);

  const headerKeywords = [
    'mã',
    'mkh',
    'khách',
    'tên',
    'ngày',
    'tuyến',
    'vùng',
    'xe',
    'trọng',
    'cước',
    'stt',
    'đơn',
    'nơi',
    'điểm',
  ];

  for (let r = 1; r <= maxScan; r++) {
    const row = ws.getRow(r);
    let nonEmptyStrings = 0;
    let keywordHits = 0;

    for (let c = 1; c <= maxCol; c++) {
      const text = extractDisplayText(row.getCell(c).value).trim();
      if (text) {
        nonEmptyStrings++;
        const lower = text.toLowerCase();
        if (headerKeywords.some((kw) => lower.includes(kw))) {
          keywordHits++;
        }
      }
    }

    const score = nonEmptyStrings + keywordHits * 3;
    if (nonEmptyStrings >= 3 && score > bestScore) {
      bestScore = score;
      bestRow = r;
    }
  }

  return bestRow;
}

export function buildHeaderCandidates(
  ws: ExcelJS.Worksheet,
  headerRow: number,
  dataStartRow: number,
  maxCol = 41
) {
  const row = ws.getRow(headerRow);
  const candidates: WorkbookPreview['headerCandidates'] = [];

  for (let c = 1; c <= maxCol; c++) {
    const headerName = extractDisplayText(row.getCell(c).value).trim();
    const samples: string[] = [];
    for (let sr = dataStartRow; sr < dataStartRow + 4 && sr <= ws.rowCount; sr++) {
      const val = extractDisplayText(ws.getRow(sr).getCell(c).value).trim();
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

export async function inspectWorkbookForLearning(
  buffer: ArrayBuffer,
  fileName: string
): Promise<WorkbookPreview> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);

  const sheetNames = wb.worksheets.map((ws) => ws.name);
  if (sheetNames.length === 0) {
    throw new Error('File Excel không chứa sheet nào.');
  }

  const defaultDataBiSheet =
    sheetNames.find((n) => n.trim().toUpperCase() === 'DATA BI') ??
    sheetNames.find((n) => n.trim().toUpperCase().includes('DATA')) ??
    sheetNames[0];

  const defaultBkSheet =
    sheetNames.find((n) => n.trim().toUpperCase() === 'BK') ??
    sheetNames.find((n) => n.trim().toUpperCase().includes('BK')) ??
    sheetNames[sheetNames.length - 1];

  const dataBiWs = wb.getWorksheet(defaultDataBiSheet) ?? wb.worksheets[0];
  const detectedHeaderRow = detectHeaderRowInSheet(dataBiWs, 41);
  const detectedDataStartRow = detectedHeaderRow + 1;

  const previewRows: WorkbookPreview['previewRows'] = [];
  const maxPreview = Math.min(20, Math.max(dataBiWs.rowCount, detectedDataStartRow + 3));
  for (let r = 1; r <= maxPreview; r++) {
    const row = dataBiWs.getRow(r);
    const cells: string[] = [];
    for (let c = 1; c <= 41; c++) {
      cells.push(extractDisplayText(row.getCell(c).value).trim());
    }
    previewRows.push({ rowNumber: r, cells });
  }

  const headerCandidates = buildHeaderCandidates(
    dataBiWs,
    detectedHeaderRow,
    detectedDataStartRow,
    41
  );

  return {
    fileName,
    sheetNames,
    defaultDataBiSheet,
    defaultBkSheet,
    detectedHeaderRow,
    detectedDataStartRow,
    previewRows,
    headerCandidates,
  };
}

export async function getSheetHeaderPreview(
  buffer: ArrayBuffer,
  sheetName: string,
  headerRow: number,
  dataStartRow: number
): Promise<{
  previewRows: WorkbookPreview['previewRows'];
  headerCandidates: WorkbookPreview['headerCandidates'];
}> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  const ws = wb.getWorksheet(sheetName);
  if (!ws) {
    throw new Error(`Không tìm thấy sheet "${sheetName}".`);
  }

  const previewRows: WorkbookPreview['previewRows'] = [];
  const maxPreview = Math.min(25, Math.max(ws.rowCount, dataStartRow + 3));
  for (let r = 1; r <= maxPreview; r++) {
    const row = ws.getRow(r);
    const cells: string[] = [];
    for (let c = 1; c <= 41; c++) {
      cells.push(extractDisplayText(row.getCell(c).value).trim());
    }
    previewRows.push({ rowNumber: r, cells });
  }

  return {
    previewRows,
    headerCandidates: buildHeaderCandidates(ws, headerRow, dataStartRow, 41),
  };
}

function analyzeBkTemplate(
  bkWs: ExcelJS.Worksheet,
  dataBiSheetName: string,
  dataBiStartRow: number
): BkTemplateMeta {
  const resolvedBkFormulas = resolveWorksheetFormulas(bkWs);
  const escapedDataBi = dataBiSheetName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const directRowRefRegex = new RegExp(
    `(?:'${escapedDataBi}'|${escapedDataBi})!\\$?[A-Z]{1,3}\\$?(${dataBiStartRow})\\b`,
    'i'
  );
  const fixedRangeRegex = new RegExp(
    `(?:'${escapedDataBi}'|${escapedDataBi})!\\$?[A-Z]{1,3}\\$?(\\d+):\\$?[A-Z]{1,3}\\$?(\\d+)`,
    'gi'
  );

  const rowsWithDirectStartRef = new Map<number, BkDetailRowFormula[]>();
  const fixedRangeWarnings = new Set<string>();
  let summaryFormulasCount = 0;

  for (const [key, formula] of resolvedBkFormulas.entries()) {
    const [rStr, cStr] = key.split(':');
    const r = parseInt(rStr, 10);
    const c = parseInt(cStr, 10);
    const noStrings = stripStringLiterals(formula);

    // Check fixed row ranges referencing DATA BI
    for (const match of noStrings.matchAll(fixedRangeRegex)) {
      const endRow = parseInt(match[2], 10);
      fixedRangeWarnings.add(
        `Ô ${colIndexToLetter(c)}${r} trên BK dùng vùng cố định ${match[0]} (đến dòng ${endRow}).`
      );
    }

    if (directRowRefRegex.test(noStrings) && !/\b(SUM|SUMIF|SUMIFS|COUNTIF|COUNTIFS|AVERAGEIF)\s*\(/i.test(noStrings)) {
      const list = rowsWithDirectStartRef.get(r) ?? [];
      list.push({
        colIndex: c,
        colLetter: colIndexToLetter(c),
        formula,
      });
      rowsWithDirectStartRef.set(r, list);
    } else {
      summaryFormulasCount++;
    }
  }

  // Find detail start row if any row directly references dataBiStartRow
  const candidateDetailRows = Array.from(rowsWithDirectStartRef.keys()).sort((a, b) => a - b);
  if (candidateDetailRows.length > 0) {
    const detailStartRow = candidateDetailRows[0];
    const detailRowFormulas = (rowsWithDirectStartRef.get(detailStartRow) ?? []).sort(
      (a, b) => a.colIndex - b.colIndex
    );

    // Count how many consecutive rows in BK follow this detail pattern
    let detailTemplateRowCount = 1;
    let checkRow = detailStartRow + 1;
    while (checkRow <= bkWs.rowCount) {
      const expectedDataBiRow = dataBiStartRow + detailTemplateRowCount;
      const rowRefRegex = new RegExp(
        `(?:'${escapedDataBi}'|${escapedDataBi})!\\$?[A-Z]{1,3}\\$?(${expectedDataBiRow})\\b`,
        'i'
      );
      let hasMatchingRef = false;
      for (const fCol of detailRowFormulas) {
        const f = resolvedBkFormulas.get(`${checkRow}:${fCol.colIndex}`);
        if (f && rowRefRegex.test(stripStringLiterals(f))) {
          hasMatchingRef = true;
          break;
        }
      }
      if (!hasMatchingRef) break;
      detailTemplateRowCount++;
      checkRow++;
    }

    return {
      sheetName: bkWs.name,
      mode: summaryFormulasCount > 0 ? 'hybrid' : 'detail',
      detailStartRow,
      detailTemplateRowCount,
      detailRowFormulas,
      summaryFormulasCount,
      fixedRangeWarnings: Array.from(fixedRangeWarnings),
    };
  }

  return {
    sheetName: bkWs.name,
    mode: 'summary',
    summaryFormulasCount,
    fixedRangeWarnings: Array.from(fixedRangeWarnings),
  };
}

export interface AnalyzeOptions {
  dataBiSheetName: string;
  bkSheetName: string;
  headerRow: number;
  dataStartRow: number;
  mkhColIndex: number;
  nameColIndex: number;
  splitRule: SplitRule;
  confirmedRules?: ConfirmedDiscrepancyRule[];
}

export async function analyzeCustomerProfile(
  buffer: ArrayBuffer,
  fileName: string,
  options: AnalyzeOptions
): Promise<CustomerProfile> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);

  const allSheetNames = wb.worksheets.map((w) => w.name);
  const dataBiWs = wb.getWorksheet(options.dataBiSheetName);
  if (!dataBiWs) {
    throw new Error(`Không tìm thấy sheet "${options.dataBiSheetName}".`);
  }
  const bkWs = wb.getWorksheet(options.bkSheetName);
  if (!bkWs) {
    throw new Error(`Không tìm thấy sheet bảng kê "${options.bkSheetName}".`);
  }

  const warnings: string[] = [];
  if (options.dataBiSheetName.trim().toUpperCase() !== 'DATA BI') {
    warnings.push(`Tên sheet dữ liệu là "${options.dataBiSheetName}" (khác tên chuẩn "DATA BI").`);
  }
  if (options.bkSheetName.trim().toUpperCase() !== 'BK') {
    warnings.push(`Tên sheet bảng kê là "${options.bkSheetName}" (khác tên chuẩn "BK").`);
  }

  const date1904 = Boolean((wb.properties as { date1904?: boolean } | undefined)?.date1904);
  const definedModel = wb.definedNames?.model;
  if (Array.isArray(definedModel)) {
    for (const dn of definedModel) {
      const ranges = Array.isArray(dn?.ranges) ? dn.ranges : [];
      if (ranges.some((r) => typeof r === 'string' && r.includes('['))) {
        warnings.push(
          `Vùng đặt tên "${dn.name}" tham chiếu tới file Excel bên ngoài (${ranges.join(', ')}), trình duyệt không thể tự đọc file ngoài.`
        );
      }
    }
  }

  const referenceSheetNames = allSheetNames.filter(
    (name) => name !== options.dataBiSheetName && name !== options.bkSheetName
  );

  // Extract 41 raw headers (A:AO)
  const headerRowObj = dataBiWs.getRow(options.headerRow);
  const rawHeaders: string[] = [];
  for (let c = 1; c <= 41; c++) {
    rawHeaders.push(extractDisplayText(headerRowObj.getCell(c).value).trim());
  }

  // Determine last row with any data in A:AO
  let lastDataRow = options.dataStartRow - 1;
  for (let r = options.dataStartRow; r <= dataBiWs.rowCount; r++) {
    const row = dataBiWs.getRow(r);
    let hasRaw = false;
    for (let c = 1; c <= 41; c++) {
      const txt = extractDisplayText(row.getCell(c).value).trim();
      if (txt !== '') {
        hasRaw = true;
        break;
      }
    }
    if (hasRaw) {
      lastDataRow = r;
    }
  }

  if (lastDataRow < options.dataStartRow) {
    throw new Error(
      `Không tìm thấy dòng dữ liệu nào trong vùng A:AO từ dòng ${options.dataStartRow} trở đi.`
    );
  }

  const rawRowCountInLearnedFile = lastDataRow - options.dataStartRow + 1;

  // Identify MKH and Name uniqueness across data rows
  const mkhToNames = new Map<string, Set<string>>();
  const nameToMkhs = new Map<string, Set<string>>();
  let emptyMkhRows = 0;
  let splitFailedRows = 0;

  for (let r = options.dataStartRow; r <= lastDataRow; r++) {
    const row = dataBiWs.getRow(r);
    const mkhRaw = extractDisplayText(row.getCell(options.mkhColIndex).value);
    const nameRaw = extractDisplayText(row.getCell(options.nameColIndex).value);
    const parsed = splitMkhAndName(mkhRaw, nameRaw, options.splitRule);

    if (parsed.splitFailed) splitFailedRows++;
    if (!parsed.mkh) {
      emptyMkhRows++;
      continue;
    }

    const namesSet = mkhToNames.get(parsed.mkh) ?? new Set<string>();
    if (parsed.name) namesSet.add(parsed.name);
    mkhToNames.set(parsed.mkh, namesSet);

    if (parsed.name) {
      const mkhsSet = nameToMkhs.get(parsed.name) ?? new Set<string>();
      mkhsSet.add(parsed.mkh);
      nameToMkhs.set(parsed.name, mkhsSet);
    }
  }

  if (emptyMkhRows > 0) {
    warnings.push(`Có ${emptyMkhRows} dòng trong DATA BI bị trống Mã khách hàng (MKH).`);
  }
  if (splitFailedRows > 0) {
    warnings.push(
      `Có ${splitFailedRows} dòng không tách được MKH và Tên theo dấu phân cách "${options.splitRule.delimiter}".`
    );
  }

  const distinctMkhs = Array.from(mkhToNames.keys());
  if (distinctMkhs.length === 0) {
    throw new Error('Không đọc được Mã khách hàng (MKH) nào từ cột đã chọn.');
  }
  if (distinctMkhs.length > 1) {
    warnings.push(
      `File mẫu chứa ${distinctMkhs.length} MKH khác nhau (${distinctMkhs.join(', ')}). Hồ sơ sẽ dùng MKH đầu tiên "${distinctMkhs[0]}".`
    );
  }

  for (const [mkhKey, namesSet] of mkhToNames.entries()) {
    if (namesSet.size > 1) {
      warnings.push(
        `MKH "${mkhKey}" đang gắn với ${namesSet.size} tên khách hàng khác nhau: ${Array.from(namesSet).join(' | ')}.`
      );
    }
  }
  for (const [nameKey, mkhsSet] of nameToMkhs.entries()) {
    if (mkhsSet.size > 1) {
      warnings.push(
        `Tên khách hàng "${nameKey}" đang gắn với ${mkhsSet.size} MKH khác nhau: ${Array.from(mkhsSet).join(', ')}.`
      );
    }
  }

  const primaryMkh = distinctMkhs[0];
  const primaryNames = Array.from(mkhToNames.get(primaryMkh) ?? []);
  const primaryCustomerName = primaryNames[0] || primaryMkh;

  // Resolve all formulas in DATA BI
  const resolvedDataBiFormulas = resolveWorksheetFormulas(dataBiWs);
  const maxCol = Math.max(41, dataBiWs.columnCount || 41);

  const formulaColumns: FormulaColumnSpec[] = [];
  const selfTestSnapshots: SelfTestCellSnapshot[] = [];

  for (let col = 42; col <= maxCol; col++) {
    const colLetter = colIndexToLetter(col);
    const headerName = extractDisplayText(headerRowObj.getCell(col).value).trim();

    // Check if this column has any formula in dataStartRow..lastDataRow
    let hasAnyFormula = false;
    for (let r = options.dataStartRow; r <= lastDataRow; r++) {
      if (resolvedDataBiFormulas.has(`${r}:${col}`)) {
        hasAnyFormula = true;
        break;
      }
    }

    if (!hasAnyFormula && !headerName) {
      continue;
    }

    const firstRowFormulaRaw = resolvedDataBiFormulas.get(`${options.dataStartRow}:${col}`) ?? null;
    if (!hasAnyFormula) {
      // Column has a header in AP+ but no formulas in any data row
      formulaColumns.push({
        colIndex: col,
        colLetter,
        headerName: headerName || `Cột ${colLetter}`,
        firstRowFormula: '',
        normalizedPattern: '',
        isConsistent: false,
        inconsistentRows: [
          {
            rowNumber: options.dataStartRow,
            formula: null,
            reason: 'Cột có tiêu đề từ AP trở đi nhưng không có công thức ở các dòng dữ liệu.',
          },
        ],
        referencedSheets: [],
        vietnameseExplanation: 'Cột không chứa công thức Excel.',
        unsupportedFunctions: [],
      });
      continue;
    }

    // Use first row with formula if dataStartRow is missing (and flag dataStartRow as inconsistent!)
    let baselineRow = options.dataStartRow;
    let baselineFormula = firstRowFormulaRaw;
    if (!baselineFormula) {
      for (let r = options.dataStartRow + 1; r <= lastDataRow; r++) {
        const candidate = resolvedDataBiFormulas.get(`${r}:${col}`);
        if (candidate) {
          baselineRow = r;
          baselineFormula = candidate;
          break;
        }
      }
    }

    const finalFirstFormula = ensureLeadingEquals(baselineFormula!);
    const normalizedPattern = normalizeFormulaPattern(finalFirstFormula, baselineRow);
    const inconsistentRows: InconsistentRowInfo[] = [];
    const unsupportedSet = new Set<string>(detectUnsupportedFunctions(finalFirstFormula));
    const refSheetSet = new Set<string>(extractReferencedSheets(finalFirstFormula, allSheetNames));

    for (let r = options.dataStartRow; r <= lastDataRow; r++) {
      const cellFormula = resolvedDataBiFormulas.get(`${r}:${col}`) ?? null;
      const cellVal = dataBiWs.getRow(r).getCell(col).value;

      if (!cellFormula) {
        const rawTxt = extractDisplayText(cellVal).trim();
        inconsistentRows.push({
          rowNumber: r,
          formula: rawTxt || null,
          reason: rawTxt ? `Giá trị nhập tay "${rawTxt}" thay vì công thức` : 'Ô trống (thiếu công thức)',
        });
      } else {
        const rowPattern = normalizeFormulaPattern(cellFormula, r);
        if (rowPattern !== normalizedPattern) {
          inconsistentRows.push({
            rowNumber: r,
            formula: cellFormula,
            reason: 'Công thức khác quy luật dòng dữ liệu đầu tiên',
          });
        }
        for (const fn of detectUnsupportedFunctions(cellFormula)) {
          unsupportedSet.add(fn);
        }
        for (const sh of extractReferencedSheets(cellFormula, allSheetNames)) {
          refSheetSet.add(sh);
        }
        selfTestSnapshots.push({
          sheetName: options.dataBiSheetName,
          row: r,
          col,
          address: `${colLetter}${r}`,
          formula: cellFormula,
          expectedValue: extractPrimitiveValue(cellVal, date1904),
        });
      }
    }

    const cleanFirstRowFormula =
      firstRowFormulaRaw ?? shiftFormula(finalFirstFormula, options.dataStartRow - baselineRow, 0);
    const referencedSheets = Array.from(refSheetSet);
    formulaColumns.push({
      colIndex: col,
      colLetter,
      headerName: headerName || `Cột ${colLetter}`,
      firstRowFormula: cleanFirstRowFormula,
      normalizedPattern,
      isConsistent: inconsistentRows.length === 0 && Boolean(firstRowFormulaRaw),
      inconsistentRows,
      referencedSheets,
      vietnameseExplanation: explainFormulaInVietnamese(
        finalFirstFormula,
        headerName || colLetter,
        referencedSheets
      ),
      unsupportedFunctions: Array.from(unsupportedSet),
    });
  }

  // Snapshot BK formula cells for Self-Test
  const resolvedBkFormulas = resolveWorksheetFormulas(bkWs);
  for (const [key, bkFormula] of resolvedBkFormulas.entries()) {
    const [rStr, cStr] = key.split(':');
    const r = parseInt(rStr, 10);
    const c = parseInt(cStr, 10);
    const cellVal = bkWs.getRow(r).getCell(c).value;
    selfTestSnapshots.push({
      sheetName: options.bkSheetName,
      row: r,
      col: c,
      address: `${colIndexToLetter(c)}${r}`,
      formula: bkFormula,
      expectedValue: extractPrimitiveValue(cellVal, date1904),
    });
  }

  const bkMeta = analyzeBkTemplate(bkWs, options.dataBiSheetName, options.dataStartRow);

  // Run 100% self-reconciliation & auto-calibrate engine configuration against the learned file
  const { calcConfig, learningCalibration } = calibrateWorkbookEngine({
    wb,
    date1904,
    dataBiSheetName: options.dataBiSheetName,
    formulaColumns,
    selfTestSnapshots,
    confirmedRules: options.confirmedRules ?? [],
  });

  if (learningCalibration.totalChecked > 0 && learningCalibration.mismatchedCount > 0) {
    warnings.push(
      `Khi đối chiếu lại ${learningCalibration.totalChecked} ô công thức với kết quả gốc trong file vừa tải, còn ${learningCalibration.mismatchedCount} ô chưa khớp (${learningCalibration.sampleMismatches[0]?.diagnosedCause ?? 'kiểm tra chi tiết bên dưới'}).`
    );
  }

  const templateWorkbookBase64 = arrayBufferToBase64(buffer);
  const now = new Date().toISOString();

  return {
    mkh: primaryMkh,
    customerName: primaryCustomerName,
    learnedAt: now,
    updatedAt: now,
    sourceFileName: fileName,
    dataBiSheetName: options.dataBiSheetName,
    bkSheetName: options.bkSheetName,
    dataBiHeaderRow: options.headerRow,
    dataBiStartRow: options.dataStartRow,
    rawHeaders,
    mkhColIndex: options.mkhColIndex,
    nameColIndex: options.nameColIndex,
    splitRule: options.splitRule,
    formulaColumns,
    referenceSheetNames,
    bkMeta,
    templateWorkbookBase64,
    rawRowCountInLearnedFile,
    selfTestSnapshots,
    calcConfig,
    learningCalibration,
    warnings,
  };
}

function calibrateWorkbookEngine(params: {
  wb: ExcelJS.Workbook;
  date1904: boolean;
  dataBiSheetName: string;
  formulaColumns: FormulaColumnSpec[];
  selfTestSnapshots: SelfTestCellSnapshot[];
  confirmedRules?: ConfirmedDiscrepancyRule[];
}): {
  calcConfig: EngineCalcConfig;
  learningCalibration: LearningCalibrationReport;
} {
  const {
    wb,
    date1904,
    dataBiSheetName,
    formulaColumns,
    selfTestSnapshots,
    confirmedRules = [],
  } = params;

  if (selfTestSnapshots.length === 0) {
    return {
      calcConfig: { ...DEFAULT_CALC_CONFIG },
      learningCalibration: {
        totalChecked: 0,
        matchedCount: 0,
        mismatchedCount: 0,
        usedAutoCalibration: false,
        appliedConfigLabel: describeCalcConfigVi(DEFAULT_CALC_CONFIG),
        sampleMismatches: [],
      },
    };
  }

  const namedExpressions = extractNamedExpressionsFromWorkbook(wb);
  const hfSheets: HfSheetInput[] = wb.worksheets.map((ws) => {
    const resolved = resolveWorksheetFormulas(ws);
    return {
      name: ws.name,
      grid: worksheetToHfGrid(ws, resolved, date1904),
    };
  });

  const fcByCol = new Map(formulaColumns.map((fc) => [fc.colIndex, fc]));

  let bestConfig: EngineCalcConfig = DEFAULT_CALC_CONFIG;
  let bestMatchedCount = -1;
  let bestMismatches: SelfTestMismatch[] = [];
  let bestIndex = 0;

  for (let idx = 0; idx < CANDIDATE_CALC_CONFIGS.length; idx++) {
    const candidate = CANDIDATE_CALC_CONFIGS[idx];
    const engine = createEvaluatedEngine(hfSheets, {
      namedExpressions,
      date1904,
      calcConfig: candidate,
    });

    let matched = 0;
    const mismatches: SelfTestMismatch[] = [];

    try {
      for (const snap of selfTestSnapshots) {
        const calcVal = engine.getCellValue(snap.sheetName, snap.row, snap.col);
        const expVal = snap.expectedValue;
        if (isCellValueMatch(expVal, calcVal)) {
          matched++;
        } else {
          const fc = snap.sheetName === dataBiSheetName ? fcByCol.get(snap.col) : undefined;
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
            matched++;
          } else if (mismatches.length < 50 || idx === 0 || matched > bestMatchedCount) {
            mismatches.push(candidateMismatch);
          }
        }
      }
    } finally {
      engine.destroy();
    }

    if (matched > bestMatchedCount) {
      bestMatchedCount = matched;
      bestConfig = candidate;
      bestMismatches = mismatches;
      bestIndex = idx;
    }

    if (matched === selfTestSnapshots.length) {
      break;
    }
  }

  return {
    calcConfig: { ...bestConfig },
    learningCalibration: {
      totalChecked: selfTestSnapshots.length,
      matchedCount: bestMatchedCount,
      mismatchedCount: selfTestSnapshots.length - bestMatchedCount,
      usedAutoCalibration: bestIndex > 0,
      appliedConfigLabel: describeCalcConfigVi(bestConfig),
      sampleMismatches: bestMismatches.slice(0, 50),
    },
  };
}
