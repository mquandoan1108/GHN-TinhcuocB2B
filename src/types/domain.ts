export interface SplitRule {
  mode: 'separate' | 'combined';
  delimiter: string;
  mkhPosition: 'first' | 'second';
}

export interface InconsistentRowInfo {
  rowNumber: number;
  formula: string | null;
  reason: string;
}

export interface FormulaColumnSpec {
  colIndex: number; // 1-based (>= 42, i.e., AP+)
  colLetter: string;
  headerName: string;
  firstRowFormula: string;
  normalizedPattern: string;
  isConsistent: boolean;
  inconsistentRows: InconsistentRowInfo[];
  referencedSheets: string[];
  vietnameseExplanation: string;
  unsupportedFunctions: string[];
}

export interface BkDetailRowFormula {
  colIndex: number;
  colLetter: string;
  formula: string;
}

export interface BkTemplateMeta {
  sheetName: string;
  mode: 'summary' | 'detail' | 'hybrid';
  detailStartRow?: number;
  detailTemplateRowCount?: number;
  detailRowFormulas?: BkDetailRowFormula[];
  summaryFormulasCount: number;
  fixedRangeWarnings: string[];
}

export interface SelfTestCellSnapshot {
  sheetName: string;
  row: number;
  col: number;
  address: string;
  formula: string;
  expectedValue: string | number | boolean | null;
}

export interface EngineCalcConfig {
  evaluateNullToZero: boolean;
  useArrayArithmetic: boolean;
  accentSensitive: boolean;
  caseSensitive: boolean;
  useWildcards: boolean;
  leapYear1900: boolean;
  precisionRounding: number;
}

export interface LearningCalibrationReport {
  totalChecked: number;
  matchedCount: number;
  mismatchedCount: number;
  usedAutoCalibration: boolean;
  appliedConfigLabel: string;
  sampleMismatches: SelfTestMismatch[];
}

export interface CustomerProfile {
  mkh: string;
  customerName: string;
  learnedAt: string;
  updatedAt: string;
  sourceFileName: string;
  dataBiSheetName: string;
  bkSheetName: string;
  dataBiHeaderRow: number; // 1-based
  dataBiStartRow: number; // 1-based
  rawHeaders: string[]; // Length 41 (A..AO)
  mkhColIndex: number; // 1-based within 1..41
  nameColIndex: number; // 1-based within 1..41 (same as mkhColIndex if combined)
  splitRule: SplitRule;
  formulaColumns: FormulaColumnSpec[];
  referenceSheetNames: string[];
  bkMeta: BkTemplateMeta;
  templateWorkbookBase64: string;
  rawRowCountInLearnedFile: number;
  selfTestSnapshots: SelfTestCellSnapshot[];
  calcConfig?: EngineCalcConfig;
  learningCalibration?: LearningCalibrationReport;
  warnings: string[];
}

export interface ErrorLogEntry {
  id: string;
  createdAt: string;
  mkh: string;
  customerName: string;
  sheetName: string;
  cellOrColumn: string;
  calculatedValue: string;
  expectedValue: string;
  reasonOrRule: string;
  source: 'self_test' | 'export_audit' | 'manual';
}

export interface ConfirmedDiscrepancyRule {
  id: string;
  ruleKey: string;
  sheetName: string;
  colLetter: string;
  colHeader: string;
  colLabel: string;
  diagnosedCause: string;
  suggestedRule: string;
  sourceMkh: string;
  sourceCustomerName: string;
  confirmedAt: string;
  confirmedByEmail?: string;
}

export interface BackupPayload {
  version: 1;
  exportedAt: string;
  profiles: CustomerProfile[];
  errorLogs: ErrorLogEntry[];
  confirmedRules?: ConfirmedDiscrepancyRule[];
}

export interface WorkbookPreview {
  fileName: string;
  sheetNames: string[];
  defaultDataBiSheet: string;
  defaultBkSheet: string;
  detectedHeaderRow: number;
  detectedDataStartRow: number;
  previewRows: {
    rowNumber: number;
    cells: string[]; // cols 1..41 preview
  }[];
  headerCandidates: {
    colIndex: number;
    colLetter: string;
    headerName: string;
    sampleValues: string[];
  }[];
}

export interface RawCustomerGroup {
  mkh: string;
  customerName: string;
  allNamesFound: string[];
  rowIndices: number[]; // 1-based row numbers in raw sheet
  rowCount: number;
}

export interface ColumnMappingItem {
  learnedColIndex: number; // 1..41
  learnedColLetter: string;
  learnedHeader: string;
  rawColIndex: number | null; // 1-based in raw, null if unmapped/blank
  rawHeader: string | null;
  status: 'exact' | 'mapped' | 'missing';
}

export interface ExportErrorCell {
  sheetName: string;
  row: number;
  col: number;
  address: string;
  colHeader: string;
  formula: string;
  errorValue: string;
  rowContext: string;
  isLookupUnmatched: boolean;
  diagnosedCause?: string;
  suggestedRule?: string;
}

export interface FeeColumnTotal {
  colIndex: number;
  colLetter: string;
  headerName: string;
  numericSum: number;
  validCount: number;
  errorCount: number;
}

export interface BkPreviewCell {
  row: number;
  col: number;
  value: string | number | boolean | null;
  isFormula: boolean;
  isError: boolean;
  numFmt?: string;
}

export interface BkSummaryMetrics {
  totalOrders: number | null; // Tổng Đơn
  freightFee: number | null; // Cước
  vatFee: number | null; // VAT
  totalFreight: number | null; // Tổng Cước
  matchedLabels: string[];
}

export interface ExportAuditReport {
  mkh: string;
  customerName: string;
  month: string; // '01'..'12'
  year: string; // 4 digits
  rowCount: number;
  feeTotals: FeeColumnTotal[];
  errorCells: ExportErrorCell[];
  unmatchedRowNumbers: number[];
  unsupportedFormulaWarnings: string[];
  bkRangeWarnings: string[];
  relatedErrorLogs: ErrorLogEntry[];
  bkPreviewRows: BkPreviewCell[][];
  bkColCount: number;
  bkSummary?: BkSummaryMetrics;
}

export interface SelfTestMismatch {
  sheetName: string;
  address: string;
  row: number;
  col: number;
  colHeader?: string;
  formula: string;
  expectedValue: string | number | boolean | null;
  calculatedValue: string | number | boolean | null;
  diagnosedCause: string;
  suggestedRule: string;
}

export interface DiagnosticGroupSummary {
  groupKey: string;
  sheetName: string;
  colLetter?: string;
  colHeader?: string;
  colLabel: string;
  count: number;
  sampleAddress: string;
  sampleCalculated: string;
  sampleExpected: string;
  diagnosedCause: string;
  suggestedRule: string;
}

export interface SelfTestResult {
  mkh: string;
  customerName: string;
  runAt: string;
  totalChecked: number;
  matchedCount: number;
  mismatchedCount: number;
  confirmedMatchCount?: number;
  unsupportedFunctions: string[];
  mismatches: SelfTestMismatch[];
  diagnosticGroups: DiagnosticGroupSummary[];
}

export type BatchZipLayout = 'by_customer' | 'by_file_type';

export type BatchCustomerStatus = 'clean' | 'warning' | 'error';

export interface BatchCustomerResult {
  mkh: string;
  customerName: string;
  rowCount: number;
  fileNameA: string;
  fileNameB: string;
  status: BatchCustomerStatus;
  nameMismatchNote: string | null;
  missingMappingCount: number;
  fatalError: string | null;
  auditReport: ExportAuditReport | null;
}

export interface BatchExportSummary {
  month: string;
  year: string;
  zipFileName: string;
  zipLayout: BatchZipLayout;
  totalFilesInZip: number;
  processedItems: BatchCustomerResult[];
  zeroRowProfiles: { mkh: string; customerName: string }[];
  unlearnedCustomers: { mkh: string; customerName: string; rowCount: number }[];
}

export interface BatchExportProgress {
  current: number;
  total: number;
  mkh: string;
  customerName: string;
}

export interface OverviewCustomerRevenueItem {
  mkh: string;
  customerName: string;
  rowCount: number;
  revenue: number;
  revenueColHeader: string;
  bkTotalOrders: number | null;
  bkFreightFee: number | null;
  bkVatFee: number | null;
  bkTotalFreight: number | null;
  bkMatchedLabels: string[];
  componentFeeTotal: number;
  feeTotals: FeeColumnTotal[];
  componentFees: FeeColumnTotal[];
  errorCellCount: number;
  missingMappingCount: number;
  hasNameMismatch: boolean;
  fatalError: string | null;
}

export interface OverviewRawAnalyticsSession {
  fileName: string;
  sheetName: string;
  computedAt: string;
  totalRawCustomers: number;
  totalRawRows: number;
  matchedCustomersCount: number;
  unlearnedCustomersCount: number;
  customerItems: OverviewCustomerRevenueItem[];
}
