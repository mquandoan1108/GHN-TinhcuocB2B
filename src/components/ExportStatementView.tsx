import { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Flag,
  RotateCcw,
  Search,
  Upload,
} from 'lucide-react';
import type ExcelJS from 'exceljs';
import type {
  ColumnMappingItem,
  CustomerProfile,
  ErrorLogEntry,
  ExportAuditReport,
  RawCustomerGroup,
  SplitRule,
} from '../types/domain';
import {
  buildColumnMapping,
  extractRawCustomers,
  generateOutputBuffers,
  inspectRawWorkbook,
  runStatementCalculation,
  type RawWorkbookPreview,
} from '../engine/excelExport';
import {
  colIndexToLetter,
  formatViNumber,
  getInvalidFilenameChars,
  hasInvalidFilenameChars,
} from '../engine/formulaUtils';
import { downloadUint8ArrayAsFile, formatViDateTime } from '../utils/download';
import { saveErrorLogsBatch } from '../storage/indexedDb';
import { clearRawSheetCache } from '../engine/rawWorkbookLoader';
import { BatchExportSection } from './BatchExportSection';

interface ExportStatementViewProps {
  profiles: CustomerProfile[];
  errorLogs: ErrorLogEntry[];
  onGoToLearn: () => void;
  onLogDiscrepancy: (prefill: Partial<ErrorLogEntry>) => void;
  onErrorLogsSaved?: () => Promise<void>;
}

const MONTH_OPTIONS = [
  '01',
  '02',
  '03',
  '04',
  '05',
  '06',
  '07',
  '08',
  '09',
  '10',
  '11',
  '12',
];

export function ExportStatementView({
  profiles,
  errorLogs,
  onGoToLearn,
  onLogDiscrepancy,
  onErrorLogsSaved,
}: ExportStatementViewProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [rawBuffer, setRawBuffer] = useState<ArrayBuffer | null>(null);
  const [rawPreview, setRawPreview] = useState<RawWorkbookPreview | null>(null);

  const [rawSheet, setRawSheet] = useState('');
  const [headerRow, setHeaderRow] = useState(1);
  const [dataStartRow, setDataStartRow] = useState(2);
  const [isCombinedCol, setIsCombinedCol] = useState(false);
  const [mkhColIndex, setMkhColIndex] = useState(0);
  const [nameColIndex, setNameColIndex] = useState(0);
  const [delimiter, setDelimiter] = useState(' - ');
  const [mkhPosition, setMkhPosition] = useState<'first' | 'second'>('first');

  const [rawCustomers, setRawCustomers] = useState<RawCustomerGroup[] | null>(null);
  const [rawExtractWarnings, setRawExtractWarnings] = useState<string[]>([]);
  const [exportMode, setExportMode] = useState<'single' | 'batch'>('single');
  const [customerSearch, setCustomerSearch] = useState('');
  const [selectedMkh, setSelectedMkh] = useState<string>('');

  // Month and Year MUST start empty — never inferred automatically
  const [selectedMonth, setSelectedMonth] = useState<string>('');
  const [selectedYear, setSelectedYear] = useState<string>('');

  // Confirmation gates
  const [confirmedNameMismatch, setConfirmedNameMismatch] = useState(false);
  const [mappingItems, setMappingItems] = useState<ColumnMappingItem[] | null>(null);
  const [hasHeaderMismatch, setHasHeaderMismatch] = useState(false);
  const [confirmedHeaderMapping, setConfirmedHeaderMapping] = useState(false);

  // Calculation & Export result
  const [calculatedWb, setCalculatedWb] = useState<ExcelJS.Workbook | null>(null);
  const [auditReport, setAuditReport] = useState<ExportAuditReport | null>(null);
  const [confirmedAuditErrors, setConfirmedAuditErrors] = useState(false);
  const [selectedErrorIndices, setSelectedErrorIndices] = useState<Set<number>>(new Set());
  const [isSavingAuditBatch, setIsSavingAuditBatch] = useState(false);
  const [auditBatchSaveMsg, setAuditBatchSaveMsg] = useState<{
    type: 'ok' | 'err';
    text: string;
  } | null>(null);

  const [fileNameA, setFileNameA] = useState('');
  const [fileNameB, setFileNameB] = useState('');

  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  function resetAll() {
    clearRawSheetCache();
    setRawBuffer(null);
    setRawPreview(null);
    setRawSheet('');
    setHeaderRow(1);
    setDataStartRow(2);
    setIsCombinedCol(false);
    setMkhColIndex(0);
    setNameColIndex(0);
    setDelimiter(' - ');
    setMkhPosition('first');
    setRawCustomers(null);
    setRawExtractWarnings([]);
    setExportMode('single');
    setCustomerSearch('');
    setSelectedMkh('');
    setSelectedMonth('');
    setSelectedYear('');
    setConfirmedNameMismatch(false);
    setMappingItems(null);
    setHasHeaderMismatch(false);
    setConfirmedHeaderMapping(false);
    setCalculatedWb(null);
    setAuditReport(null);
    setConfirmedAuditErrors(false);
    setFileNameA('');
    setFileNameB('');
    setErrorMsg(null);
    if (fileInputRef.current) fileInputRef.current.value = '';
  }

  async function handleRawFileUpload(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setErrorMsg(null);
    setRawCustomers(null);
    setCalculatedWb(null);
    setAuditReport(null);

    try {
      await new Promise((r) => setTimeout(r, 20));
      const buf = await file.arrayBuffer();
      const prev = await inspectRawWorkbook(buf, file.name);
      setRawBuffer(buf);
      setRawPreview(prev);
      setRawSheet(prev.selectedSheet);
      setHeaderRow(prev.detectedHeaderRow);
      setDataStartRow(prev.detectedDataStartRow);
      setMkhColIndex(0);
      setNameColIndex(0);
    } catch (err) {
      setErrorMsg(
        err instanceof Error
          ? err.message
          : 'Không thể đọc file dữ liệu thô (.xlsx, .xlsb, .csv).'
      );
    } finally {
      setLoading(false);
    }
  }

  async function refreshRawPreview(nextSheet: string, nextHeader: number, nextStart: number) {
    if (!rawBuffer || !rawPreview) return;
    const safeH = Math.max(1, nextHeader);
    const safeS = Math.max(safeH + 1, nextStart);
    setRawSheet(nextSheet);
    setHeaderRow(safeH);
    setDataStartRow(safeS);
    setRawCustomers(null);
    setSelectedMkh('');
    setMappingItems(null);
    setCalculatedWb(null);
    setAuditReport(null);

    try {
      const prev = await inspectRawWorkbook(
        rawBuffer,
        rawPreview.fileName,
        nextSheet,
        safeH,
        safeS
      );
      setRawPreview(prev);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Lỗi đọc lại preview file raw.');
    }
  }

  async function handleExtractCustomers() {
    if (!rawBuffer || !rawPreview) return;
    setErrorMsg(null);

    if (mkhColIndex < 1) {
      setErrorMsg('Vui lòng chọn cột Mã khách hàng (MKH) trong file raw.');
      return;
    }
    if (!isCombinedCol && nameColIndex < 1) {
      setErrorMsg('Vui lòng chọn cột Tên khách hàng trong file raw.');
      return;
    }
    if (isCombinedCol && !delimiter) {
      setErrorMsg('Vui lòng nhập ký tự phân cách để tách MKH và Tên khách hàng.');
      return;
    }

    const splitRule: SplitRule = isCombinedCol
      ? { mode: 'combined', delimiter, mkhPosition }
      : { mode: 'separate', delimiter: '', mkhPosition: 'first' };

    setLoading(true);
    try {
      await new Promise((r) => setTimeout(r, 20));
      const res = await extractRawCustomers(
        rawBuffer,
        rawSheet,
        dataStartRow,
        mkhColIndex,
        isCombinedCol ? mkhColIndex : nameColIndex,
        splitRule,
        rawPreview.fileName
      );
      if (res.customers.length === 0) {
        throw new Error('Không tìm thấy dòng khách hàng nào có Mã khách hàng (MKH).');
      }
      const warns: string[] = [...res.multiNameWarnings];
      if (res.emptyMkhRowCount > 0) {
        warns.push(`Có ${res.emptyMkhRowCount} dòng có dữ liệu nhưng bị trống MKH (sẽ không khớp vào khách hàng nào).`);
      }
      if (res.splitFailedRowCount > 0) {
        warns.push(`Có ${res.splitFailedRowCount} dòng không tách được theo ký tự "${delimiter}".`);
      }
      setRawCustomers(res.customers);
      setRawExtractWarnings(warns);
      setSelectedMkh('');
      setCalculatedWb(null);
      setAuditReport(null);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Không thể trích xuất danh sách khách hàng.');
    } finally {
      setLoading(false);
    }
  }

  const filteredCustomers = useMemo(() => {
    if (!rawCustomers) return [];
    const q = customerSearch.trim().toLowerCase();
    if (!q) return rawCustomers;
    return rawCustomers.filter(
      (c) =>
        c.mkh.toLowerCase().includes(q) ||
        c.customerName.toLowerCase().includes(q) ||
        c.allNamesFound.some((n) => n.toLowerCase().includes(q))
    );
  }, [rawCustomers, customerSearch]);

  const selectedCustomer = useMemo(
    () => rawCustomers?.find((c) => c.mkh === selectedMkh) ?? null,
    [rawCustomers, selectedMkh]
  );

  const matchedProfile = useMemo(
    () =>
      selectedCustomer
        ? profiles.find(
            (p) => p.mkh.trim().toLowerCase() === selectedCustomer.mkh.trim().toLowerCase()
          ) ?? null
        : null,
    [profiles, selectedCustomer]
  );

  const nameMismatchInfo = useMemo(() => {
    if (!selectedCustomer || !matchedProfile) return null;
    const rawNames = selectedCustomer.allNamesFound;
    const profileName = matchedProfile.customerName.trim();
    const differs =
      rawNames.length > 0 &&
      rawNames.some((n) => n.trim().toLowerCase() !== profileName.toLowerCase());
    if (!differs) return null;
    return {
      rawNames,
      profileName,
    };
  }, [selectedCustomer, matchedProfile]);

  const pastErrorLogsForSelected = useMemo(() => {
    if (!matchedProfile) return [];
    return errorLogs.filter(
      (l) => l.mkh.trim().toLowerCase() === matchedProfile.mkh.trim().toLowerCase()
    );
  }, [errorLogs, matchedProfile]);

  function handleSelectCustomer(mkh: string) {
    setSelectedMkh(mkh);
    setConfirmedNameMismatch(false);
    setCalculatedWb(null);
    setAuditReport(null);
    setConfirmedAuditErrors(false);
    setErrorMsg(null);

    const prof = profiles.find(
      (p) => p.mkh.trim().toLowerCase() === mkh.trim().toLowerCase()
    );
    if (prof && rawPreview) {
      const rawHeaders = rawPreview.headerCandidates.map((h) =>
        h.headerName.startsWith('(Cột ') ? '' : h.headerName
      );
      const { hasMismatch, items } = buildColumnMapping(prof.rawHeaders, rawHeaders);
      setMappingItems(items);
      setHasHeaderMismatch(hasMismatch);
      setConfirmedHeaderMapping(!hasMismatch);
    } else {
      setMappingItems(null);
      setHasHeaderMismatch(false);
      setConfirmedHeaderMapping(false);
    }
  }

  function handleUpdateMapping(learnedColIndex: number, rawColIndex: number | null) {
    if (!mappingItems || !rawPreview) return;
    const next = mappingItems.map((item) => {
      if (item.learnedColIndex !== learnedColIndex) return item;
      const cand = rawColIndex
        ? rawPreview.headerCandidates.find((h) => h.colIndex === rawColIndex)
        : null;
      return {
        ...item,
        rawColIndex,
        rawHeader: cand ? cand.headerName : null,
        status: rawColIndex ? ('mapped' as const) : ('missing' as const),
      };
    });
    setMappingItems(next);
    setConfirmedHeaderMapping(false);
    setCalculatedWb(null);
    setAuditReport(null);
  }

  const isValidYear = /^\d{4}$/.test(selectedYear.trim());
  const isMonthYearReady = MONTH_OPTIONS.includes(selectedMonth) && isValidYear;

  async function handleRunCalculation() {
    if (!rawBuffer || !selectedCustomer || !matchedProfile || !mappingItems) return;
    setErrorMsg(null);

    if (!isMonthYearReady) {
      setErrorMsg('Vui lòng chọn đầy đủ Tháng (01–12) và Năm (4 chữ số) trước khi tính toán.');
      return;
    }
    if (nameMismatchInfo && !confirmedNameMismatch) {
      setErrorMsg('Vui lòng xác nhận sự khác biệt tên khách hàng trước khi tiếp tục.');
      return;
    }
    if (hasHeaderMismatch && !confirmedHeaderMapping) {
      setErrorMsg('Tiêu đề cột bị lệch so với hồ sơ đã học. Vui lòng kiểm tra bảng ghép cột và bấm xác nhận.');
      return;
    }

    setLoading(true);
    try {
      const { calculatedWorkbook, auditReport: report } = await runStatementCalculation({
        profile: matchedProfile,
        rawBuffer,
        rawFileName: rawPreview?.fileName,
        rawSheetName: rawSheet,
        rawRowIndices: selectedCustomer.rowIndices,
        columnMapping: mappingItems,
        month: selectedMonth,
        year: selectedYear.trim(),
        errorLogs,
      });

      setCalculatedWb(calculatedWorkbook);
      setAuditReport(report);
      setConfirmedAuditErrors(false);
      setSelectedErrorIndices(new Set(report.errorCells.map((_, i) => i)));
      setAuditBatchSaveMsg(null);

      const basePrefix = `${matchedProfile.mkh} - ${matchedProfile.customerName}`;
      setFileNameA(`${basePrefix}_Bảng tính_Tháng ${selectedMonth}_Năm ${selectedYear.trim()}.xlsx`);
      setFileNameB(`${basePrefix}_Cước vận chuyển_Tháng ${selectedMonth}_Năm ${selectedYear.trim()}.xlsx`);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Lỗi tính toán công thức bảng kê.');
    } finally {
      setLoading(false);
    }
  }

  function handleToggleAuditErrorIndex(idx: number) {
    setSelectedErrorIndices((prev) => {
      const next = new Set(prev);
      if (next.has(idx)) {
        next.delete(idx);
      } else {
        next.add(idx);
      }
      return next;
    });
  }

  async function handleSaveBatchAuditErrors() {
    if (!auditReport) return;
    const chosen = auditReport.errorCells.filter((_, idx) => selectedErrorIndices.has(idx));
    if (chosen.length === 0) {
      setAuditBatchSaveMsg({
        type: 'err',
        text: 'Vui lòng chọn ít nhất 1 ô lỗi để ghi vào Nhật ký sai sót.',
      });
      return;
    }

    setIsSavingAuditBatch(true);
    setAuditBatchSaveMsg(null);
    try {
      const nowIso = new Date().toISOString();
      const entries: ErrorLogEntry[] = chosen.map((ec, idx) => ({
        id: `err_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`,
        createdAt: nowIso,
        mkh: auditReport.mkh,
        customerName: auditReport.customerName,
        sheetName: ec.sheetName,
        cellOrColumn: `${ec.address} (${ec.colHeader})`,
        calculatedValue: ec.errorValue,
        expectedValue: '',
        reasonOrRule: ec.diagnosedCause
          ? `${ec.diagnosedCause}${ec.suggestedRule ? ` — ${ec.suggestedRule}` : ''} (${ec.rowContext})`
          : ec.isLookupUnmatched
          ? `Không khớp tuyến/vùng/giá (${ec.errorValue}) ở công thức ${ec.formula}`
          : `Lỗi công thức ${ec.errorValue}: ${ec.formula}`,
        source: 'export_audit',
      }));

      const { addedCount, skippedDuplicates } = await saveErrorLogsBatch(entries);
      if (onErrorLogsSaved) await onErrorLogsSaved();

      if (addedCount === 0 && skippedDuplicates > 0) {
        setAuditBatchSaveMsg({
          type: 'ok',
          text: `Cả ${skippedDuplicates} ô lỗi đã chọn đều đã có trong Nhật ký sai sót (bỏ qua trùng lặp).`,
        });
      } else {
        setAuditBatchSaveMsg({
          type: 'ok',
          text:
            skippedDuplicates > 0
              ? `Đã ghi mới ${addedCount} ô lỗi vào Nhật ký sai sót (bỏ qua ${skippedDuplicates} mục trùng).`
              : `Đã ghi mới ${addedCount} ô lỗi vào Nhật ký sai sót.`,
        });
      }
    } catch (err) {
      setAuditBatchSaveMsg({
        type: 'err',
        text:
          err instanceof Error
            ? err.message
            : 'Không thể ghi hàng loạt ô lỗi vào Nhật ký sai sót.',
      });
    } finally {
      setIsSavingAuditBatch(false);
    }
  }

  const auditRequiresConfirmation = Boolean(
    auditReport &&
      (auditReport.errorCells.length > 0 ||
        auditReport.unsupportedFormulaWarnings.length > 0 ||
        auditReport.bkRangeWarnings.length > 0)
  );

  const invalidCharsInA = getInvalidFilenameChars(fileNameA);
  const invalidCharsInB = getInvalidFilenameChars(fileNameB);
  const hasFilenameError =
    !fileNameA.trim() ||
    !fileNameB.trim() ||
    hasInvalidFilenameChars(fileNameA) ||
    hasInvalidFilenameChars(fileNameB);

  const canDownload =
    Boolean(calculatedWb && auditReport) &&
    (!auditRequiresConfirmation || confirmedAuditErrors) &&
    !hasFilenameError;

  async function handleDownloadFileA() {
    if (!calculatedWb || !matchedProfile || !canDownload) return;
    const { fullWorkbookBuffer } = await generateOutputBuffers(
      calculatedWb,
      matchedProfile.bkSheetName
    );
    const finalName = fileNameA.toLowerCase().endsWith('.xlsx')
      ? fileNameA
      : `${fileNameA}.xlsx`;
    downloadUint8ArrayAsFile(fullWorkbookBuffer, finalName);
  }

  async function handleDownloadFileB() {
    if (!calculatedWb || !matchedProfile || !canDownload) return;
    const { customerBkBuffer } = await generateOutputBuffers(
      calculatedWb,
      matchedProfile.bkSheetName
    );
    const finalName = fileNameB.toLowerCase().endsWith('.xlsx')
      ? fileNameB
      : `${fileNameB}.xlsx`;
    downloadUint8ArrayAsFile(customerBkBuffer, finalName);
  }

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4 border-b border-[#E2E8F0] pb-4">
        <div>
          <h1 className="text-xl font-bold text-[#0F172A]">Xuất bảng kê đối soát</h1>
          <p className="mt-1 text-sm text-[#475569]">
            Tải lên file dữ liệu thô nhiều khách hàng, chọn khách cần đối soát, chọn Tháng/Năm và xuất 2 file chuẩn (Bảng tính có công thức và Bảng kê gửi khách chỉ giữ giá trị).
          </p>
        </div>
        {rawPreview && (
          <button
            type="button"
            onClick={resetAll}
            className="inline-flex items-center gap-2 border border-[#CBD5E1] bg-white px-3.5 py-2 text-sm font-medium text-[#0F172A] hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            <RotateCcw className="h-4 w-4" />
            Tải file raw khác
          </button>
        )}
      </div>

      {errorMsg && (
        <div className="flex items-start gap-2.5 border border-red-200 bg-red-50 p-4 text-sm text-red-900">
          <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#DC2626]" />
          <span>{errorMsg}</span>
        </div>
      )}

      {/* Step 1: Upload multi-customer raw file */}
      {!rawPreview && (
        <div className="border border-dashed border-[#CBD5E1] bg-white p-10 text-center">
          <FileSpreadsheet className="mx-auto h-10 w-10 text-[#1D4ED8]" />
          <h2 className="mt-3 text-base font-semibold text-[#0F172A]">
            Tải lên file dữ liệu thô (.xlsx, .xlsb, .csv) chứa nhiều khách hàng
          </h2>
          <p className="mx-auto mt-1 max-w-xl text-sm text-[#475569]">
            Sau khi tải lên, bạn sẽ xác nhận dòng tiêu đề, chọn khách hàng theo cặp "MKH - Tên khách hàng" và chọn Tháng/Năm cần xuất bảng kê.
          </p>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xlsb,.csv,text/csv,application/vnd.ms-excel.sheet.binary.macroEnabled.12,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            onChange={handleRawFileUpload}
            className="hidden"
          />
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            disabled={loading}
            className="mt-5 inline-flex items-center gap-2 bg-[#1D4ED8] px-5 py-2.5 text-sm font-medium text-white hover:bg-blue-800 disabled:opacity-50 transition-colors"
          >
            <Upload className="h-4 w-4" />
            {loading ? 'Đang đọc file raw...' : 'Chọn file dữ liệu raw (.xlsx, .xlsb, .csv)'}
          </button>
        </div>
      )}

      {/* Step 2: Confirm raw sheet, header row, MKH & Name columns */}
      {rawPreview && !rawCustomers && (
        <div className="border border-[#E2E8F0] bg-white p-5 space-y-5">
          <div className="border-b border-[#E2E8F0] pb-3">
            <h2 className="text-base font-semibold text-[#0F172A]">
              01. Xác nhận sheet và cột MKH / Tên khách hàng trong file raw
            </h2>
            <p className="text-xs text-[#475569]">
              Tệp: <span className="font-mono text-[#0F172A]">{rawPreview.fileName}</span>
              {' · '}
              <span className="tabular-nums-mono font-medium text-[#0F172A]">
                ~{rawPreview.estimatedTotalRows.toLocaleString('vi-VN')} dòng
              </span>
            </p>
          </div>

          <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
            <div>
              <label className="block text-xs font-medium text-[#475569]">Sheet chứa dữ liệu raw</label>
              <select
                value={rawSheet}
                onChange={(e) => refreshRawPreview(e.target.value, headerRow, dataStartRow)}
                className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
              >
                {rawPreview.sheetNames.map((n) => (
                  <option key={n} value={n}>
                    {n}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block text-xs font-medium text-[#475569]">Dòng tiêu đề cột</label>
              <input
                type="number"
                min={1}
                max={200}
                value={headerRow}
                onChange={(e) => {
                  const h = parseInt(e.target.value, 10) || 1;
                  refreshRawPreview(rawSheet, h, Math.max(h + 1, dataStartRow));
                }}
                className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A]"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-[#475569]">Dòng dữ liệu đầu tiên</label>
              <input
                type="number"
                min={headerRow + 1}
                max={220}
                value={dataStartRow}
                onChange={(e) => {
                  const s = parseInt(e.target.value, 10) || headerRow + 1;
                  refreshRawPreview(rawSheet, headerRow, s);
                }}
                className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A]"
              />
            </div>
          </div>

          <div className="max-h-48 overflow-auto border border-[#E2E8F0]">
            {rawPreview.previewRows.length === 0 ? (
              <div className="p-4 text-xs text-[#64748B]">
                Sheet "{rawSheet}" chưa có dữ liệu ở vùng xem trước. Vui lòng chọn sheet dữ liệu khác ở danh sách trên.
              </div>
            ) : (
              <table className="w-full border-collapse text-left text-xs">
                <tbody>
                  {rawPreview.previewRows.map((r) => (
                    <tr
                      key={r.rowNumber}
                      onClick={() => refreshRawPreview(rawSheet, r.rowNumber, r.rowNumber + 1)}
                      className={`cursor-pointer border-b border-[#E2E8F0] ${
                        r.rowNumber === headerRow
                          ? 'bg-blue-50 font-semibold text-[#1D4ED8]'
                          : r.rowNumber === dataStartRow
                          ? 'bg-emerald-50/70'
                          : 'hover:bg-slate-50'
                      }`}
                    >
                      <td className="sticky left-0 border-r border-[#E2E8F0] bg-inherit px-2.5 py-1.5 font-mono whitespace-nowrap">
                        Dòng {r.rowNumber}
                        {r.rowNumber === headerRow ? ' (Tiêu đề)' : ''}
                      </td>
                      {r.cells.slice(0, 12).map((val, idx) => (
                        <td key={idx} className="max-w-[160px] truncate border-r border-[#E2E8F0] px-2.5 py-1.5">
                          {val || '—'}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>

          <div>
            <label className="inline-flex items-center gap-2 text-sm text-[#0F172A]">
              <input
                type="checkbox"
                checked={isCombinedCol}
                onChange={(e) => setIsCombinedCol(e.target.checked)}
                className="h-4 w-4 accent-[#1D4ED8]"
              />
              MKH và Tên khách hàng nằm chung trong 1 cột của file raw
            </label>

            <div className="mt-3 grid grid-cols-1 gap-4 md:grid-cols-2">
              <div>
                <label className="block text-xs font-medium text-[#475569]">
                  {isCombinedCol ? 'Cột chứa chung MKH + Tên' : 'Cột Mã khách hàng (MKH)'}{' '}
                  <span className="text-[#DC2626]">*</span>
                </label>
                <select
                  value={mkhColIndex}
                  onChange={(e) => setMkhColIndex(Number(e.target.value))}
                  className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A]"
                >
                  <option value={0}>-- Chọn cột --</option>
                  {rawPreview.headerCandidates.map((c) => (
                    <option key={c.colIndex} value={c.colIndex}>
                      Cột {c.colLetter}: {c.headerName}{' '}
                      {c.sampleValues[0] ? `(VD: ${c.sampleValues[0]})` : ''}
                    </option>
                  ))}
                </select>
              </div>

              {!isCombinedCol ? (
                <div>
                  <label className="block text-xs font-medium text-[#475569]">
                    Cột Tên khách hàng <span className="text-[#DC2626]">*</span>
                  </label>
                  <select
                    value={nameColIndex}
                    onChange={(e) => setNameColIndex(Number(e.target.value))}
                    className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A]"
                  >
                    <option value={0}>-- Chọn cột --</option>
                    {rawPreview.headerCandidates.map((c) => (
                      <option key={c.colIndex} value={c.colIndex}>
                        Cột {c.colLetter}: {c.headerName}{' '}
                        {c.sampleValues[0] ? `(VD: ${c.sampleValues[0]})` : ''}
                      </option>
                    ))}
                  </select>
                </div>
              ) : (
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-xs font-medium text-[#475569]">Ký tự phân cách</label>
                    <input
                      type="text"
                      value={delimiter}
                      onChange={(e) => setDelimiter(e.target.value)}
                      className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-[#475569]">Vị trí MKH</label>
                    <select
                      value={mkhPosition}
                      onChange={(e) => setMkhPosition(e.target.value as 'first' | 'second')}
                      className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm"
                    >
                      <option value="first">MKH đứng trước</option>
                      <option value="second">MKH đứng sau</option>
                    </select>
                  </div>
                </div>
              )}
            </div>
          </div>

          <div className="flex justify-end">
            <button
              type="button"
              onClick={handleExtractCustomers}
              disabled={loading}
              className="bg-[#1D4ED8] px-5 py-2.5 text-sm font-medium text-white hover:bg-blue-800 disabled:opacity-50"
            >
              {loading
                ? `Đang đọc & lọc ~${rawPreview.estimatedTotalRows.toLocaleString('vi-VN')} dòng...`
                : 'Đọc danh sách khách hàng trong raw'}
            </button>
          </div>
        </div>
      )}

      {/* Step 3: Select customer, Month/Year, check gates & mapping */}
      {rawPreview && rawCustomers && (
        <div className="space-y-6">
          {rawExtractWarnings.length > 0 && (
            <div className="border border-amber-200 bg-amber-50 p-4 text-xs text-amber-950">
              <div className="flex items-center gap-2 font-semibold">
                <AlertTriangle className="h-4 w-4 text-[#D97706]" />
                <span>Lưu ý khi đọc file raw</span>
              </div>
              <ul className="mt-1.5 list-disc space-y-1 pl-5">
                {rawExtractWarnings.map((w, i) => (
                  <li key={i}>{w}</li>
                ))}
              </ul>
            </div>
          )}

          {/* Mode Switcher: Single Customer vs All Learned Customers (Batch .zip) */}
          <div className="flex flex-wrap items-center justify-between gap-4 border border-[#E2E8F0] bg-white px-5 py-3">
            <div className="flex items-center gap-6 border-b border-transparent text-sm font-medium">
              <button
                type="button"
                onClick={() => setExportMode('single')}
                className={`border-b-2 py-1.5 transition-colors whitespace-nowrap shrink-0 ${
                  exportMode === 'single'
                    ? 'border-[#1D4ED8] text-[#1D4ED8]'
                    : 'border-transparent text-[#475569] hover:text-[#0F172A]'
                }`}
              >
                Xuất từng khách hàng
              </button>
              <button
                type="button"
                onClick={() => setExportMode('batch')}
                className={`border-b-2 py-1.5 transition-colors whitespace-nowrap shrink-0 ${
                  exportMode === 'batch'
                    ? 'border-[#1D4ED8] text-[#1D4ED8]'
                    : 'border-transparent text-[#475569] hover:text-[#0F172A]'
                }`}
              >
                Xuất tất cả khách đã học (.zip)
              </button>
            </div>
            <button
              type="button"
              onClick={() => setRawCustomers(null)}
              className="text-xs font-medium text-[#1D4ED8] hover:underline whitespace-nowrap shrink-0"
            >
              Đổi cột MKH/Tên
            </button>
          </div>

          {exportMode === 'batch' && rawBuffer ? (
            <BatchExportSection
              profiles={profiles}
              rawCustomers={rawCustomers}
              rawPreview={rawPreview}
              rawBuffer={rawBuffer}
              rawSheet={rawSheet}
              errorLogs={errorLogs}
              selectedMonth={selectedMonth}
              selectedYear={selectedYear}
              onChangeMonth={setSelectedMonth}
              onChangeYear={setSelectedYear}
              onErrorLogsSaved={onErrorLogsSaved}
              onGoToLearn={onGoToLearn}
            />
          ) : (
            <>
              <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
            {/* Customer selector with search */}
            <div className="border border-[#E2E8F0] bg-white p-5 lg:col-span-7">
              <div className="flex items-center justify-between gap-3">
                <h2 className="text-base font-semibold text-[#0F172A]">
                  02. Chọn khách hàng trong file raw ({rawCustomers.length})
                </h2>
                <button
                  type="button"
                  onClick={() => setRawCustomers(null)}
                  className="text-xs text-[#1D4ED8] hover:underline"
                >
                  Đổi cột MKH/Tên
                </button>
              </div>

              <div className="relative mt-3">
                <Search className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-[#64748B]" />
                <input
                  type="text"
                  value={customerSearch}
                  onChange={(e) => setCustomerSearch(e.target.value)}
                  placeholder="Tìm theo Mã khách hàng (MKH) hoặc Tên khách hàng..."
                  className="w-full border border-[#CBD5E1] bg-[#F8FAFC] py-2 pl-9 pr-3 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:bg-white focus:outline-none"
                />
              </div>

              <div className="mt-3 max-h-64 overflow-y-auto border border-[#E2E8F0] divide-y divide-[#E2E8F0]">
                {filteredCustomers.length === 0 ? (
                  <div className="p-4 text-center text-xs text-[#64748B]">
                    Không tìm thấy khách hàng khớp "{customerSearch}".
                  </div>
                ) : (
                  filteredCustomers.map((c) => {
                    const hasProfile = profiles.some(
                      (p) => p.mkh.trim().toLowerCase() === c.mkh.trim().toLowerCase()
                    );
                    const isSelected = selectedMkh === c.mkh;
                    return (
                      <button
                        key={c.mkh}
                        type="button"
                        onClick={() => handleSelectCustomer(c.mkh)}
                        className={`flex w-full items-center justify-between gap-3 px-3.5 py-2.5 text-left text-sm transition-colors ${
                          isSelected ? 'bg-blue-50 text-[#1D4ED8]' : 'hover:bg-slate-50 text-[#0F172A]'
                        }`}
                      >
                        <div className="min-w-0">
                          <div className="truncate font-medium">
                            <span className="font-mono">{c.mkh}</span> - {c.customerName}
                          </div>
                          <div className="mt-0.5 text-xs text-[#64748B] tabular-nums-mono">
                            {formatViNumber(c.rowCount)} dòng trong raw ·{' '}
                            {hasProfile ? (
                              <span className="text-[#16A34A]">Đã có hồ sơ</span>
                            ) : (
                              <span className="text-[#DC2626]">Chưa học hồ sơ</span>
                            )}
                          </div>
                        </div>
                      </button>
                    );
                  })
                )}
              </div>
            </div>

            {/* Month & Year selection */}
            <div className="border border-[#E2E8F0] bg-white p-5 lg:col-span-5 flex flex-col justify-between">
              <div>
                <h2 className="text-base font-semibold text-[#0F172A]">
                  03. Chọn Tháng và Năm xuất bảng kê
                </h2>
                <p className="mt-1 text-xs text-[#475569]">
                  Bắt buộc chọn tường minh Tháng (01–12) và Năm (4 chữ số). Hệ thống không tự suy luận từ dữ liệu hay ngày hiện tại.
                </p>

                <div className="mt-4 grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-xs font-medium text-[#475569]">
                      Tháng (2 chữ số) <span className="text-[#DC2626]">*</span>
                    </label>
                    <select
                      value={selectedMonth}
                      onChange={(e) => {
                        setSelectedMonth(e.target.value);
                        setCalculatedWb(null);
                        setAuditReport(null);
                      }}
                      className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A]"
                    >
                      <option value="">-- Chọn tháng --</option>
                      {MONTH_OPTIONS.map((m) => (
                        <option key={m} value={m}>
                          Tháng {m}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-[#475569]">
                      Năm (4 chữ số) <span className="text-[#DC2626]">*</span>
                    </label>
                    <input
                      type="text"
                      inputMode="numeric"
                      maxLength={4}
                      value={selectedYear}
                      onChange={(e) => {
                        setSelectedYear(e.target.value.replace(/\D/g, '').slice(0, 4));
                        setCalculatedWb(null);
                        setAuditReport(null);
                      }}
                      placeholder="VD: 2026"
                      className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A]"
                    />
                  </div>
                </div>
              </div>

              <div className="mt-5 border-t border-[#E2E8F0] pt-4 text-xs text-[#475569]">
                {selectedCustomer ? (
                  <div>
                    Đang chọn:{' '}
                    <strong className="text-[#0F172A]">
                      {selectedCustomer.mkh} - {selectedCustomer.customerName}
                    </strong>{' '}
                    ({formatViNumber(selectedCustomer.rowCount)} dòng)
                  </div>
                ) : (
                  <div>Chưa chọn khách hàng.</div>
                )}
              </div>
            </div>
          </div>

          {/* Validation Gate: Missing Profile */}
          {selectedCustomer && !matchedProfile && (
            <div className="flex flex-wrap items-center justify-between gap-4 border border-red-200 bg-red-50 p-5 text-sm text-red-950">
              <div className="flex items-start gap-2.5">
                <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0 text-[#DC2626]" />
                <div>
                  <div className="font-semibold">
                    MKH "{selectedCustomer.mkh}" chưa có hồ sơ đã học
                  </div>
                  <div className="mt-1 text-xs">
                    Hệ thống dừng tính toán và không thể xuất bảng kê vì chưa có công thức và bảng giá cho khách hàng này.
                  </div>
                </div>
              </div>
              <button
                type="button"
                onClick={onGoToLearn}
                className="bg-[#1D4ED8] px-4 py-2 text-xs font-medium text-white hover:bg-blue-800 whitespace-nowrap shrink-0"
              >
                Đi tới Học khách hàng
              </button>
            </div>
          )}

          {/* Error log warnings for selected customer (proactive memory check) */}
          {selectedCustomer && matchedProfile && pastErrorLogsForSelected.length > 0 && (
            <div className="border border-amber-200 bg-amber-50 p-4 text-sm text-amber-950">
              <div className="flex items-center gap-2 font-semibold">
                <AlertTriangle className="h-4 w-4 text-[#D97706]" />
                <span>
                  Nhật ký sai sót có {pastErrorLogsForSelected.length} lưu ý trước đây cho khách hàng {matchedProfile.mkh}
                </span>
              </div>
              <ul className="mt-2 space-y-1.5 text-xs">
                {pastErrorLogsForSelected.map((log) => (
                  <li key={log.id} className="border-t border-amber-200/70 pt-1.5">
                    <span className="font-mono font-semibold">
                      [{log.sheetName} / {log.cellOrColumn}]
                    </span>{' '}
                    {log.reasonOrRule} (App từng tính: {log.calculatedValue || '—'} · Đúng:{' '}
                    {log.expectedValue || '—'} · Ngày {formatViDateTime(log.createdAt)})
                  </li>
                ))}
              </ul>
            </div>
          )}

          {/* Validation Gate: Name mismatch for same MKH */}
          {selectedCustomer && matchedProfile && nameMismatchInfo && (
            <div className="border border-amber-300 bg-amber-50 p-5 text-sm text-amber-950">
              <div className="flex items-start gap-2.5">
                <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0 text-[#D97706]" />
                <div className="space-y-2">
                  <div className="font-semibold">
                    Cảnh báo lệch tên khách hàng cho cùng MKH "{matchedProfile.mkh}"
                  </div>
                  <div className="text-xs leading-relaxed">
                    Tên lưu trong hồ sơ: <strong>"{nameMismatchInfo.profileName}"</strong>
                    <br />
                    Tên trong file raw mới: <strong>"{nameMismatchInfo.rawNames.join(' | ')}"</strong>
                  </div>
                  <label className="inline-flex items-center gap-2 pt-1 text-xs font-medium text-[#0F172A]">
                    <input
                      type="checkbox"
                      checked={confirmedNameMismatch}
                      onChange={(e) => setConfirmedNameMismatch(e.target.checked)}
                      className="h-4 w-4 accent-[#1D4ED8]"
                    />
                    Tôi đã kiểm tra và xác nhận tiếp tục tính cho hồ sơ "{matchedProfile.mkh} - {matchedProfile.customerName}"
                  </label>
                </div>
              </div>
            </div>
          )}

          {/* Validation Gate: Column Header Mismatch */}
          {selectedCustomer && matchedProfile && mappingItems && hasHeaderMismatch && (
            <div className="border border-amber-300 bg-white p-5">
              <div className="flex flex-wrap items-start justify-between gap-3 border-b border-[#E2E8F0] pb-3">
                <div className="flex items-start gap-2.5">
                  <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0 text-[#D97706]" />
                  <div>
                    <h3 className="text-base font-semibold text-[#0F172A]">
                      Tiêu đề cột file raw bị lệch so với vùng A:AO của hồ sơ đã học
                    </h3>
                    <p className="mt-0.5 text-xs text-[#475569]">
                      Hệ thống đã dừng để bạn kiểm tra và tự ghép cột. Không tự ý đoán các cột bị đổi tên hoặc đổi vị trí.
                    </p>
                  </div>
                </div>
              </div>

              <div className="mt-4 max-h-80 overflow-y-auto border border-[#E2E8F0]">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] font-semibold text-[#475569]">
                      <th className="px-3 py-2">Cột A:AO</th>
                      <th className="px-3 py-2">Tiêu đề trong hồ sơ đã học</th>
                      <th className="px-3 py-2">Trạng thái</th>
                      <th className="px-3 py-2">Ghép với cột trong file raw</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#E2E8F0]">
                    {mappingItems
                      .filter((m) => m.learnedHeader || m.rawColIndex !== null)
                      .map((m) => (
                        <tr
                          key={m.learnedColIndex}
                          className={m.status === 'missing' ? 'bg-red-50/50' : ''}
                        >
                          <td className="whitespace-nowrap px-3 py-2 font-mono font-semibold text-[#1D4ED8]">
                            {m.learnedColLetter}
                          </td>
                          <td className="px-3 py-2 font-medium text-[#0F172A]">
                            {m.learnedHeader || '(Cột trống trong mẫu)'}
                          </td>
                          <td className="whitespace-nowrap px-3 py-2">
                            {m.status === 'exact' ? (
                              <span className="text-[#16A34A]">Khớp vị trí</span>
                            ) : m.status === 'mapped' ? (
                              <span className="text-[#D97706]">Khác vị trí / Đã ghép</span>
                            ) : (
                              <span className="font-medium text-[#DC2626]">Không tìm thấy cột</span>
                            )}
                          </td>
                          <td className="px-3 py-2">
                            <select
                              value={m.rawColIndex ?? 0}
                              onChange={(e) => {
                                const v = Number(e.target.value);
                                handleUpdateMapping(m.learnedColIndex, v === 0 ? null : v);
                              }}
                              className="w-full border border-[#CBD5E1] bg-white px-2 py-1 text-xs text-[#0F172A]"
                            >
                              <option value={0}>-- Để trống (không lấy dữ liệu) --</option>
                              {rawPreview.headerCandidates.map((c) => (
                                <option key={c.colIndex} value={c.colIndex}>
                                  Cột {c.colLetter}: {c.headerName}
                                </option>
                              ))}
                            </select>
                          </td>
                        </tr>
                      ))}
                  </tbody>
                </table>
              </div>

              <div className="mt-4 flex items-center justify-between gap-4">
                <label className="inline-flex items-center gap-2 text-xs font-medium text-[#0F172A]">
                  <input
                    type="checkbox"
                    checked={confirmedHeaderMapping}
                    onChange={(e) => setConfirmedHeaderMapping(e.target.checked)}
                    className="h-4 w-4 accent-[#1D4ED8]"
                  />
                  Tôi đã kiểm tra và xác nhận bảng ghép cột A:AO trên là chính xác
                </label>
              </div>
            </div>
          )}

          {/* Action button to calculate */}
          {selectedCustomer && matchedProfile && (
            <div className="flex flex-wrap items-center justify-between gap-4 border border-[#E2E8F0] bg-white p-4">
              <div className="text-xs text-[#475569]">
                {!isMonthYearReady ? (
                  <span className="font-medium text-[#DC2626]">
                    Vui lòng chọn Tháng (01–12) và Năm (4 chữ số) ở bước 03 để tiếp tục.
                  </span>
                ) : (
                  <span>
                    Sẵn sàng đưa {formatViNumber(selectedCustomer.rowCount)} dòng vào DATA BI và chạy toàn bộ công thức của hồ sơ {matchedProfile.mkh}.
                  </span>
                )}
              </div>
              <button
                type="button"
                onClick={handleRunCalculation}
                disabled={
                  loading ||
                  !isMonthYearReady ||
                  Boolean(nameMismatchInfo && !confirmedNameMismatch) ||
                  (hasHeaderMismatch && !confirmedHeaderMapping)
                }
                className="bg-[#1D4ED8] px-5 py-2.5 text-sm font-medium text-white hover:bg-blue-800 disabled:cursor-not-allowed disabled:opacity-50 transition-colors whitespace-nowrap shrink-0"
              >
                {loading ? 'Đang chạy công thức...' : 'Tính toán & Kiểm tra trước khi xuất'}
              </button>
            </div>
          )}

          {/* Step 4: Pre-export Audit & 2 Download Buttons */}
          {auditReport && calculatedWb && matchedProfile && (
            <div className="space-y-6 border border-[#E2E8F0] bg-white p-5">
              <div className="flex flex-wrap items-center justify-between gap-4 border-b border-[#E2E8F0] pb-4">
                <div>
                  <h2 className="text-lg font-bold text-[#0F172A]">
                    04. Kiểm tra trước khi xuất: {auditReport.mkh} - {auditReport.customerName}
                  </h2>
                  <p className="mt-1 text-xs text-[#475569] tabular-nums-mono">
                    Kỳ đối soát: Tháng {auditReport.month} / Năm {auditReport.year} · Số dòng dữ liệu:{' '}
                    {formatViNumber(auditReport.rowCount)} · Ô lỗi: {formatViNumber(auditReport.errorCells.length)}
                  </p>
                </div>
              </div>

              {/* Fee Column Totals */}
              <div>
                <h3 className="text-sm font-semibold text-[#0F172A]">
                  Tổng hợp các cột phí từ AP trở đi (định dạng vi-VN)
                </h3>
                <div className="mt-2 overflow-x-auto border border-[#E2E8F0]">
                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] font-semibold text-[#475569]">
                        <th className="px-3 py-2">Cột</th>
                        <th className="px-3 py-2">Tên cột phí</th>
                        <th className="px-3 py-2 text-right">Ô tính hợp lệ</th>
                        <th className="px-3 py-2 text-right">Ô lỗi</th>
                        <th className="px-3 py-2 text-right">Tổng cộng</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#E2E8F0]">
                      {auditReport.feeTotals.map((ft) => (
                        <tr key={ft.colIndex}>
                          <td className="px-3 py-2 font-mono font-semibold text-[#1D4ED8]">
                            {ft.colLetter}
                          </td>
                          <td className="px-3 py-2 font-medium text-[#0F172A]">{ft.headerName}</td>
                          <td className="px-3 py-2 text-right tabular-nums-mono text-[#334155]">
                            {formatViNumber(ft.validCount)}
                          </td>
                          <td
                            className={`px-3 py-2 text-right tabular-nums-mono font-medium ${
                              ft.errorCount > 0 ? 'text-[#DC2626]' : 'text-[#16A34A]'
                            }`}
                          >
                            {formatViNumber(ft.errorCount)}
                          </td>
                          <td className="px-3 py-2 text-right font-mono font-semibold text-[#0F172A] tabular-nums-mono">
                            {formatViNumber(ft.numericSum)}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Unsupported & BK Range Warnings */}
              {(auditReport.unsupportedFormulaWarnings.length > 0 ||
                auditReport.bkRangeWarnings.length > 0) && (
                <div className="border border-amber-200 bg-amber-50 p-4 text-xs text-amber-950">
                  <div className="flex items-center gap-2 font-semibold">
                    <AlertTriangle className="h-4 w-4 text-[#D97706]" />
                    <span>Cảnh báo phạm vi công thức và hàm Excel</span>
                  </div>
                  <ul className="mt-1.5 list-disc space-y-1 pl-5">
                    {auditReport.unsupportedFormulaWarnings.map((w, i) => (
                      <li key={`u-${i}`}>{w}</li>
                    ))}
                    {auditReport.bkRangeWarnings.map((w, i) => (
                      <li key={`r-${i}`}>{w}</li>
                    ))}
                  </ul>
                </div>
              )}

              {/* Error cells & unmatched route/zone/price rows */}
              {auditReport.errorCells.length > 0 ? (
                <div>
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h3 className="text-sm font-semibold text-[#DC2626]">
                        Phát hiện {auditReport.errorCells.length} ô lỗi / dòng không khớp vùng-tuyến-giá
                      </h3>
                      {auditReport.unmatchedRowNumbers.length > 0 && (
                        <div className="mt-0.5 text-xs text-[#475569] tabular-nums-mono">
                          Dòng #N/A trên DATA BI: {auditReport.unmatchedRowNumbers.slice(0, 15).join(', ')}
                          {auditReport.unmatchedRowNumbers.length > 15 ? '...' : ''}
                        </div>
                      )}
                    </div>
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={() =>
                          setSelectedErrorIndices(new Set(auditReport.errorCells.map((_, i) => i)))
                        }
                        className="border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs text-[#334155] hover:bg-slate-50"
                      >
                        Chọn tất cả
                      </button>
                      <button
                        type="button"
                        onClick={() => setSelectedErrorIndices(new Set())}
                        className="border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs text-[#334155] hover:bg-slate-50"
                      >
                        Bỏ chọn
                      </button>
                      <button
                        type="button"
                        onClick={handleSaveBatchAuditErrors}
                        disabled={isSavingAuditBatch || selectedErrorIndices.size === 0}
                        className="inline-flex items-center gap-1.5 bg-[#1D4ED8] px-3 py-1 text-xs font-medium text-white hover:bg-blue-800 disabled:cursor-not-allowed disabled:opacity-50"
                      >
                        <Flag className="h-3.5 w-3.5" />
                        {isSavingAuditBatch
                          ? 'Đang ghi...'
                          : `Ghi hàng loạt ô lỗi vào Nhật ký sai sót (${selectedErrorIndices.size})`}
                      </button>
                    </div>
                  </div>

                  {auditBatchSaveMsg && (
                    <div
                      className={`mt-2 flex items-start gap-2 border p-2.5 text-xs ${
                        auditBatchSaveMsg.type === 'ok'
                          ? 'border-emerald-200 bg-emerald-50 text-emerald-950'
                          : 'border-red-200 bg-red-50 text-red-950'
                      }`}
                    >
                      {auditBatchSaveMsg.type === 'ok' ? (
                        <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#16A34A]" />
                      ) : (
                        <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#DC2626]" />
                      )}
                      <span>{auditBatchSaveMsg.text}</span>
                    </div>
                  )}

                  <div className="mt-2 max-h-80 overflow-auto border border-red-200">
                    <table className="w-full border-collapse text-left text-xs">
                      <thead>
                        <tr className="border-b border-red-200 bg-red-50 font-semibold text-red-950">
                          <th className="w-8 px-3 py-2 text-center">Chọn</th>
                          <th className="px-3 py-2">Sheet</th>
                          <th className="px-3 py-2">Ô</th>
                          <th className="px-3 py-2">Tên cột</th>
                          <th className="px-3 py-2">Mã lỗi</th>
                          <th className="px-3 py-2">Dòng dữ liệu</th>
                          <th className="px-3 py-2">Chẩn đoán nguyên nhân</th>
                          <th className="px-3 py-2">Công thức</th>
                          <th className="px-3 py-2 text-right">Ghi nhận</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-red-100">
                        {auditReport.errorCells.map((ec, idx) => (
                          <tr key={idx} className="hover:bg-red-50/40">
                            <td className="px-3 py-2 text-center">
                              <input
                                type="checkbox"
                                checked={selectedErrorIndices.has(idx)}
                                onChange={() => handleToggleAuditErrorIndex(idx)}
                                className="h-3.5 w-3.5 accent-[#1D4ED8]"
                              />
                            </td>
                            <td className="whitespace-nowrap px-3 py-2 text-[#475569]">
                              {ec.sheetName}
                            </td>
                            <td className="whitespace-nowrap px-3 py-2 font-mono font-semibold text-[#0F172A]">
                              {ec.address}
                            </td>
                            <td className="px-3 py-2 text-[#0F172A]">{ec.colHeader}</td>
                            <td className="whitespace-nowrap px-3 py-2 font-mono font-semibold text-[#DC2626]">
                              {ec.errorValue}
                            </td>
                            <td className="whitespace-nowrap px-3 py-2 text-[#475569]">
                              {ec.rowContext}
                            </td>
                            <td className="max-w-xs px-3 py-2 text-[#334155]">
                              <div className="font-medium text-[#0F172A]">
                                {ec.diagnosedCause ?? (ec.isLookupUnmatched ? 'Không khớp tra cứu' : 'Lỗi công thức')}
                              </div>
                              {ec.suggestedRule && (
                                <div className="mt-0.5 text-[#64748B]">{ec.suggestedRule}</div>
                              )}
                            </td>
                            <td className="max-w-xs break-all px-3 py-2 font-mono text-[#334155]">
                              {ec.formula}
                            </td>
                            <td className="whitespace-nowrap px-3 py-2 text-right">
                              <button
                                type="button"
                                onClick={() =>
                                  onLogDiscrepancy({
                                    mkh: auditReport.mkh,
                                    customerName: auditReport.customerName,
                                    sheetName: ec.sheetName,
                                    cellOrColumn: ec.address,
                                    calculatedValue: ec.errorValue,
                                    expectedValue: '',
                                    reasonOrRule: ec.diagnosedCause
                                      ? `${ec.diagnosedCause}${ec.suggestedRule ? ` (${ec.suggestedRule})` : ''} — ${ec.formula}`
                                      : ec.isLookupUnmatched
                                      ? `Không khớp tuyến/vùng/giá (${ec.errorValue}) ở công thức ${ec.formula}`
                                      : `Lỗi công thức ${ec.errorValue}: ${ec.formula}`,
                                    source: 'export_audit',
                                  })
                                }
                                className="inline-flex items-center gap-1 text-[#1D4ED8] hover:underline"
                              >
                                <Flag className="h-3.5 w-3.5" />
                                Ghi nhật ký
                              </button>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              ) : (
                <div className="flex items-center gap-2.5 border border-emerald-200 bg-emerald-50 p-3.5 text-sm text-emerald-950">
                  <CheckCircle2 className="h-5 w-5 shrink-0 text-[#16A34A]" />
                  <span>Không có ô lỗi công thức (#N/A, #REF!, #VALUE!) nào trên DATA BI và BK.</span>
                </div>
              )}

              {/* Explicit confirmation if errors/warnings exist */}
              {auditRequiresConfirmation && (
                <div className="border border-red-200 bg-red-50/70 p-4">
                  <label className="flex items-start gap-2.5 text-sm font-medium text-red-950">
                    <input
                      type="checkbox"
                      checked={confirmedAuditErrors}
                      onChange={(e) => setConfirmedAuditErrors(e.target.checked)}
                      className="mt-0.5 h-4 w-4 accent-[#DC2626]"
                    />
                    <span>
                      Tôi đã kiểm tra danh sách ô lỗi / cảnh báo ở trên (hệ thống không tự điền giá trị hay làm tròn thay) và xác nhận vẫn muốn tải 2 file Excel.
                    </span>
                  </label>
                </div>
              )}

              {/* BK Preview */}
              <div>
                <h3 className="text-sm font-semibold text-[#0F172A]">
                  Xem trước số liệu sheet "{matchedProfile.bkSheetName}"
                </h3>
                <div className="mt-2 max-h-72 overflow-auto border border-[#E2E8F0]">
                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] font-mono text-[#64748B]">
                        <th className="border-r border-[#E2E8F0] px-2 py-1">#</th>
                        {Array.from({ length: auditReport.bkColCount }, (_, i) => (
                          <th key={i} className="border-r border-[#E2E8F0] px-2 py-1">
                            {colIndexToLetter(i + 1)}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {auditReport.bkPreviewRows.map((rowArr, rIdx) => {
                        const hasAny = rowArr.some(
                          (c) => c.value !== null && c.value !== ''
                        );
                        if (!hasAny) return null;
                        return (
                          <tr key={rIdx} className="border-b border-[#E2E8F0] hover:bg-slate-50/60">
                            <td className="border-r border-[#E2E8F0] bg-[#F8FAFC] px-2 py-1 font-mono text-[#64748B]">
                              {rIdx + 1}
                            </td>
                            {rowArr.map((cell, cIdx) => (
                              <td
                                key={cIdx}
                                className={`max-w-[180px] truncate border-r border-[#E2E8F0] px-2 py-1 ${
                                  cell.isError
                                    ? 'bg-red-50 font-mono font-semibold text-[#DC2626]'
                                    : typeof cell.value === 'number'
                                    ? 'text-right font-mono tabular-nums-mono text-[#0F172A]'
                                    : 'text-[#334155]'
                                }`}
                              >
                                {cell.value === null || cell.value === ''
                                  ? ''
                                  : typeof cell.value === 'number'
                                  ? formatViNumber(cell.value)
                                  : String(cell.value)}
                              </td>
                            ))}
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Filename validation & 2 Download Buttons */}
              <div className="border-t border-[#E2E8F0] pt-5 space-y-4">
                <h3 className="text-sm font-semibold text-[#0F172A]">
                  Tải xuống 2 file kết quả (.xlsx)
                </h3>

                {(invalidCharsInA.length > 0 || invalidCharsInB.length > 0) && (
                  <div className="flex items-start gap-2.5 border border-amber-300 bg-amber-50 p-3.5 text-xs text-amber-950">
                    <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#D97706]" />
                    <div>
                      <strong>Tên file chứa ký tự không hợp lệ trong hệ điều hành:</strong>{' '}
                      <span className="font-mono">
                        {Array.from(new Set([...invalidCharsInA, ...invalidCharsInB])).join(' ')}
                      </span>
                      . Vui lòng tự sửa tên file ở ô bên dưới trước khi tải (hệ thống không tự ý thay thế ký tự).
                    </div>
                  </div>
                )}

                <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                  <div className="border border-[#E2E8F0] bg-[#F8FAFC] p-4">
                    <div className="text-xs font-semibold text-[#0F172A]">
                      File 1: Bảng tính đầy đủ (giữ công thức DATA BI, sheet tham chiếu và BK)
                    </div>
                    <input
                      type="text"
                      value={fileNameA}
                      onChange={(e) => setFileNameA(e.target.value)}
                      className={`mt-2 w-full border px-3 py-1.5 text-xs font-mono bg-white ${
                        invalidCharsInA.length > 0 ? 'border-[#DC2626]' : 'border-[#CBD5E1]'
                      }`}
                    />
                    <button
                      type="button"
                      onClick={handleDownloadFileA}
                      disabled={!canDownload}
                      className="mt-3 inline-flex items-center gap-2 bg-[#1D4ED8] px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 disabled:cursor-not-allowed disabled:opacity-50 transition-colors"
                    >
                      <Download className="h-4 w-4" />
                      Tải File Bảng tính
                    </button>
                  </div>

                  <div className="border border-[#E2E8F0] bg-[#F8FAFC] p-4">
                    <div className="text-xs font-semibold text-[#0F172A]">
                      File 2: Cước vận chuyển gửi khách (chỉ sheet BK, paste giá trị, không còn công thức)
                    </div>
                    <input
                      type="text"
                      value={fileNameB}
                      onChange={(e) => setFileNameB(e.target.value)}
                      className={`mt-2 w-full border px-3 py-1.5 text-xs font-mono bg-white ${
                        invalidCharsInB.length > 0 ? 'border-[#DC2626]' : 'border-[#CBD5E1]'
                      }`}
                    />
                    <button
                      type="button"
                      onClick={handleDownloadFileB}
                      disabled={!canDownload}
                      className="mt-3 inline-flex items-center gap-2 bg-[#0F766E] px-4 py-2 text-sm font-medium text-white hover:bg-teal-800 disabled:cursor-not-allowed disabled:opacity-50 transition-colors"
                    >
                      <Download className="h-4 w-4" />
                      Tải File Cước vận chuyển
                    </button>
                  </div>
                </div>
              </div>
            </div>
          )}
            </>
          )}
        </div>
      )}
    </div>
  );
}
