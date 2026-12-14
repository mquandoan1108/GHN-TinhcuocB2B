import { Fragment, useMemo, useState } from 'react';
import {
  AlertTriangle,
  Archive,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Download,
  Flag,
} from 'lucide-react';
import type {
  BatchCustomerResult,
  BatchExportProgress,
  BatchExportSummary,
  BatchZipLayout,
  CustomerProfile,
  ErrorLogEntry,
  RawCustomerGroup,
} from '../types/domain';
import {
  computeBatchCoverage,
  runBatchStatementExport,
  type RawWorkbookPreview,
} from '../engine/excelExport';
import { formatViNumber } from '../engine/formulaUtils';
import { saveErrorLogsBatch } from '../storage/indexedDb';
import { downloadUint8ArrayAsFile } from '../utils/download';

const MONTH_OPTIONS = ['01', '02', '03', '04', '05', '06', '07', '08', '09', '10', '11', '12'];

interface BatchExportSectionProps {
  profiles: CustomerProfile[];
  rawCustomers: RawCustomerGroup[];
  rawPreview: RawWorkbookPreview;
  rawBuffer: ArrayBuffer;
  rawSheet: string;
  errorLogs: ErrorLogEntry[];
  selectedMonth: string;
  selectedYear: string;
  onChangeMonth: (month: string) => void;
  onChangeYear: (year: string) => void;
  onErrorLogsSaved?: () => Promise<void>;
  onGoToLearn: () => void;
}

export function BatchExportSection({
  profiles,
  rawCustomers,
  rawPreview,
  rawBuffer,
  rawSheet,
  errorLogs,
  selectedMonth,
  selectedYear,
  onChangeMonth,
  onChangeYear,
  onErrorLogsSaved,
  onGoToLearn,
}: BatchExportSectionProps) {
  const [zipLayout, setZipLayout] = useState<BatchZipLayout>('by_customer');
  const [running, setRunning] = useState(false);
  const [progress, setProgress] = useState<BatchExportProgress | null>(null);
  const [batchError, setBatchError] = useState<string | null>(null);

  const [zipBuffer, setZipBuffer] = useState<Uint8Array | null>(null);
  const [summary, setSummary] = useState<BatchExportSummary | null>(null);

  const [statusFilter, setStatusFilter] = useState<'all' | 'issues' | 'clean'>('all');
  const [expandedMkh, setExpandedMkh] = useState<string | null>(null);
  const [showCoverageLists, setShowCoverageLists] = useState(false);
  const [savingLogsMkh, setSavingLogsMkh] = useState<string | null>(null);
  const [logSaveMsg, setLogSaveMsg] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const coverage = useMemo(
    () => computeBatchCoverage(profiles, rawCustomers),
    [profiles, rawCustomers]
  );

  const isValidYear = /^\d{4}$/.test(selectedYear.trim());
  const isMonthYearReady = MONTH_OPTIONS.includes(selectedMonth) && isValidYear;

  const rawHeaders = useMemo(
    () =>
      rawPreview.headerCandidates.map((h) =>
        h.headerName.startsWith('(Cột ') ? '' : h.headerName
      ),
    [rawPreview]
  );

  async function handleRunBatch() {
    if (!isMonthYearReady || coverage.matchedPairs.length === 0) return;
    setRunning(true);
    setBatchError(null);
    setSummary(null);
    setZipBuffer(null);
    setExpandedMkh(null);
    setLogSaveMsg(null);
    setProgress({
      current: 0,
      total: coverage.matchedPairs.length,
      mkh: coverage.matchedPairs[0].profile.mkh,
      customerName: coverage.matchedPairs[0].profile.customerName,
    });

    try {
      await new Promise((r) => setTimeout(r, 20));
      const res = await runBatchStatementExport({
        profiles,
        rawCustomers,
        rawHeaders,
        rawBuffer,
        rawFileName: rawPreview.fileName,
        rawSheetName: rawSheet,
        month: selectedMonth,
        year: selectedYear.trim(),
        zipLayout,
        errorLogs,
        onProgress: (p) => setProgress(p),
      });
      setZipBuffer(res.zipBuffer);
      setSummary(res.summary);
    } catch (err) {
      setBatchError(
        err instanceof Error ? err.message : 'Lỗi khi chạy xuất bảng kê hàng loạt.'
      );
    } finally {
      setRunning(false);
      setProgress(null);
    }
  }

  function handleDownloadZip() {
    if (!zipBuffer || !summary) return;
    downloadUint8ArrayAsFile(zipBuffer, summary.zipFileName, 'application/zip');
  }

  async function handleSaveCustomerErrorsToLog(item: BatchCustomerResult) {
    if (!item.auditReport || item.auditReport.errorCells.length === 0) return;
    setSavingLogsMkh(item.mkh);
    setLogSaveMsg(null);
    try {
      const nowIso = new Date().toISOString();
      const entries: ErrorLogEntry[] = item.auditReport.errorCells.map((ec, idx) => ({
        id: `err_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`,
        createdAt: nowIso,
        mkh: item.mkh,
        customerName: item.customerName,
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
      setLogSaveMsg({
        type: 'ok',
        text:
          addedCount === 0 && skippedDuplicates > 0
            ? `Các ô lỗi của ${item.mkh} đều đã có sẵn trong Nhật ký sai sót.`
            : `Đã ghi ${addedCount} ô lỗi của ${item.mkh} vào Nhật ký sai sót${skippedDuplicates > 0 ? ` (bỏ qua ${skippedDuplicates} mục trùng)` : ''}.`,
      });
    } catch (err) {
      setLogSaveMsg({
        type: 'err',
        text: err instanceof Error ? err.message : 'Không thể lưu vào Nhật ký sai sót.',
      });
    } finally {
      setSavingLogsMkh(null);
    }
  }

  async function handleSaveAllBatchErrorsToLog() {
    if (!summary) return;
    const allEntries: ErrorLogEntry[] = [];
    const nowIso = new Date().toISOString();
    let seq = 0;

    for (const item of summary.processedItems) {
      if (!item.auditReport || item.auditReport.errorCells.length === 0) continue;
      for (const ec of item.auditReport.errorCells) {
        allEntries.push({
          id: `err_${Date.now()}_${seq++}_${Math.random().toString(36).slice(2, 6)}`,
          createdAt: nowIso,
          mkh: item.mkh,
          customerName: item.customerName,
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
        });
      }
    }

    if (allEntries.length === 0) return;
    setSavingLogsMkh('__ALL__');
    setLogSaveMsg(null);
    try {
      const { addedCount, skippedDuplicates } = await saveErrorLogsBatch(allEntries);
      if (onErrorLogsSaved) await onErrorLogsSaved();
      setLogSaveMsg({
        type: 'ok',
        text:
          addedCount === 0 && skippedDuplicates > 0
            ? 'Tất cả ô lỗi trong đợt chạy đều đã có sẵn trong Nhật ký sai sót.'
            : `Đã ghi mới ${addedCount} ô lỗi vào Nhật ký sai sót${skippedDuplicates > 0 ? ` (bỏ qua ${skippedDuplicates} mục trùng)` : ''}.`,
      });
    } catch (err) {
      setLogSaveMsg({
        type: 'err',
        text: err instanceof Error ? err.message : 'Không thể lưu hàng loạt vào Nhật ký sai sót.',
      });
    } finally {
      setSavingLogsMkh(null);
    }
  }

  const filteredItems = useMemo(() => {
    if (!summary) return [];
    if (statusFilter === 'issues') {
      return summary.processedItems.filter((i) => i.status !== 'clean');
    }
    if (statusFilter === 'clean') {
      return summary.processedItems.filter((i) => i.status === 'clean');
    }
    return summary.processedItems;
  }, [summary, statusFilter]);

  const counts = useMemo(() => {
    if (!summary) return { clean: 0, warning: 0, error: 0, totalErrorCells: 0 };
    let clean = 0;
    let warning = 0;
    let error = 0;
    let totalErrorCells = 0;
    for (const item of summary.processedItems) {
      if (item.status === 'clean') clean++;
      else if (item.status === 'warning') warning++;
      else error++;
      totalErrorCells += item.auditReport?.errorCells.length ?? 0;
    }
    return { clean, warning, error, totalErrorCells };
  }, [summary]);

  return (
    <div className="space-y-6">
      {/* Coverage Overview + Month/Year + ZIP Layout */}
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        <div className="border border-[#E2E8F0] bg-white p-5 lg:col-span-7 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-[#E2E8F0] pb-3">
            <div>
              <h2 className="text-base font-semibold text-[#0F172A]">
                02. Đối soát phủ khách hàng trước khi xuất hàng loạt
              </h2>
              <p className="mt-0.5 text-xs text-[#475569]">
                Chỉ xuất các khách hàng đã học có dòng phát sinh trong file raw; khách 0 dòng và khách mới sẽ được liệt kê riêng.
              </p>
            </div>
            <button
              type="button"
              onClick={() => setShowCoverageLists((prev) => !prev)}
              className="inline-flex items-center gap-1 text-xs font-medium text-[#1D4ED8] hover:underline whitespace-nowrap shrink-0"
            >
              {showCoverageLists ? (
                <ChevronDown className="h-3.5 w-3.5" />
              ) : (
                <ChevronRight className="h-3.5 w-3.5" />
              )}
              {showCoverageLists ? 'Ẩn danh sách đối chiếu' : 'Xem khách 0 dòng / chưa học'}
            </button>
          </div>

          <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
            <div className="border border-[#E2E8F0] bg-[#F8FAFC] p-3.5">
              <div className="text-xs text-[#475569]">Khách đã học sẽ xuất</div>
              <div className="mt-1 text-2xl font-bold text-[#1D4ED8] tabular-nums-mono">
                {coverage.matchedPairs.length}
              </div>
              <div className="mt-0.5 text-[11px] text-[#64748B] tabular-nums-mono">
                {coverage.matchedPairs.length * 2} file Excel (File A + B)
              </div>
            </div>

            <div className="border border-[#E2E8F0] bg-[#F8FAFC] p-3.5">
              <div className="text-xs text-[#475569]">Đã học nhưng 0 dòng raw</div>
              <div className="mt-1 text-2xl font-bold text-[#0F172A] tabular-nums-mono">
                {coverage.zeroRowProfiles.length}
              </div>
              <div className="mt-0.5 text-[11px] text-[#64748B]">Bỏ qua không tạo file</div>
            </div>

            <div className="border border-[#E2E8F0] bg-[#F8FAFC] p-3.5">
              <div className="text-xs text-[#475569]">Mới trong raw chưa học</div>
              <div className="mt-1 text-2xl font-bold text-[#D97706] tabular-nums-mono">
                {coverage.unlearnedCustomers.length}
              </div>
              <div className="mt-0.5 text-[11px] text-[#64748B]">Cần học hồ sơ riêng</div>
            </div>
          </div>

          <div>
            <label className="block text-xs font-medium text-[#475569]">
              Cấu trúc thư mục trong gói .zip
            </label>
            <div className="mt-1.5 grid grid-cols-1 gap-2 sm:grid-cols-2">
              <label
                className={`flex cursor-pointer items-start gap-2 border p-3 text-xs ${
                  zipLayout === 'by_customer'
                    ? 'border-[#1D4ED8] bg-blue-50/50 text-[#0F172A]'
                    : 'border-[#E2E8F0] bg-white text-[#475569]'
                }`}
              >
                <input
                  type="radio"
                  name="zipLayout"
                  checked={zipLayout === 'by_customer'}
                  onChange={() => setZipLayout('by_customer')}
                  className="mt-0.5 accent-[#1D4ED8]"
                />
                <span>
                  <strong className="block text-[#0F172A]">Mỗi khách 1 thư mục</strong>
                  <span className="text-[11px] text-[#64748B]">
                    MKH - Tên KH / File A & File B
                  </span>
                </span>
              </label>

              <label
                className={`flex cursor-pointer items-start gap-2 border p-3 text-xs ${
                  zipLayout === 'by_file_type'
                    ? 'border-[#1D4ED8] bg-blue-50/50 text-[#0F172A]'
                    : 'border-[#E2E8F0] bg-white text-[#475569]'
                }`}
              >
                <input
                  type="radio"
                  name="zipLayout"
                  checked={zipLayout === 'by_file_type'}
                  onChange={() => setZipLayout('by_file_type')}
                  className="mt-0.5 accent-[#1D4ED8]"
                />
                <span>
                  <strong className="block text-[#0F172A]">Chia theo loại File A / File B</strong>
                  <span className="text-[11px] text-[#64748B]">
                    01_Bang_tinh_File_A & 02_Gui_khach_File_B
                  </span>
                </span>
              </label>
            </div>
          </div>
        </div>

        {/* Month & Year + Run Batch Trigger */}
        <div className="border border-[#E2E8F0] bg-white p-5 lg:col-span-5 flex flex-col justify-between space-y-4">
          <div>
            <h2 className="text-base font-semibold text-[#0F172A]">
              03. Chọn Tháng / Năm và chạy hàng loạt
            </h2>
            <p className="mt-1 text-xs text-[#475569]">
              Tháng và Năm được áp dụng cho toàn bộ file trong gói .zip.
            </p>

            <div className="mt-4 grid grid-cols-2 gap-4">
              <div>
                <label className="block text-xs font-medium text-[#475569]">
                  Tháng (2 chữ số) <span className="text-[#DC2626]">*</span>
                </label>
                <select
                  value={selectedMonth}
                  onChange={(e) => onChangeMonth(e.target.value)}
                  disabled={running}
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
                  disabled={running}
                  onChange={(e) => onChangeYear(e.target.value.replace(/\D/g, '').slice(0, 4))}
                  placeholder="VD: 2026"
                  className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A]"
                />
              </div>
            </div>
          </div>

          <div className="border-t border-[#E2E8F0] pt-4 space-y-3">
            {!isMonthYearReady && (
              <div className="text-xs font-medium text-[#DC2626]">
                Vui lòng chọn Tháng (01–12) và Năm (4 chữ số) trước khi chạy.
              </div>
            )}
            {coverage.matchedPairs.length === 0 && (
              <div className="text-xs font-medium text-[#DC2626]">
                Không có khách hàng đã học nào xuất hiện trong file raw này.
              </div>
            )}
            <button
              type="button"
              onClick={handleRunBatch}
              disabled={running || !isMonthYearReady || coverage.matchedPairs.length === 0}
              className="flex w-full items-center justify-center gap-2 bg-[#1D4ED8] px-5 py-2.5 text-sm font-medium text-white hover:bg-blue-800 disabled:cursor-not-allowed disabled:opacity-50 transition-colors"
            >
              <Archive className="h-4 w-4" />
              {running
                ? 'Đang tính toán & đóng gói .zip...'
                : `Chạy & đóng gói .zip (${coverage.matchedPairs.length} khách)`}
            </button>
          </div>
        </div>
      </div>

      {/* Live Progress Bar */}
      {running && progress && (
        <div className="border border-[#CBD5E1] bg-white p-5 space-y-2.5">
          <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
            <span className="font-semibold text-[#0F172A]">
              Đang xử lý khách hàng <span className="font-mono text-[#1D4ED8]">{progress.mkh}</span> —{' '}
              {progress.customerName}
            </span>
            <span className="font-mono text-[#475569] tabular-nums-mono">
              {progress.current} / {progress.total}
            </span>
          </div>
          <div className="h-2 w-full overflow-hidden bg-[#E2E8F0]">
            <div
              className="h-full bg-[#1D4ED8] transition-all duration-150"
              style={{
                width: `${progress.total > 0 ? Math.round((progress.current / progress.total) * 100) : 0}%`,
              }}
            />
          </div>
        </div>
      )}

      {batchError && (
        <div className="flex items-start gap-2.5 border border-red-200 bg-red-50 p-4 text-sm text-red-900">
          <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#DC2626]" />
          <span>{batchError}</span>
        </div>
      )}

      {/* Optional Pre-run / Post-run Coverage Lists */}
      {(showCoverageLists || summary) &&
        (coverage.zeroRowProfiles.length > 0 || coverage.unlearnedCustomers.length > 0) && (
          <div className="grid grid-cols-1 gap-6 lg:grid-cols-2">
            <div className="border border-[#E2E8F0] bg-white p-4">
              <h3 className="text-sm font-semibold text-[#0F172A]">
                Khách đã học nhưng tháng này 0 dòng trong raw ({coverage.zeroRowProfiles.length})
              </h3>
              {coverage.zeroRowProfiles.length === 0 ? (
                <p className="mt-2 text-xs text-[#64748B]">
                  Tất cả khách hàng đã học đều có phát sinh dữ liệu tháng này.
                </p>
              ) : (
                <div className="mt-2 max-h-48 overflow-y-auto border border-[#E2E8F0] divide-y divide-[#E2E8F0] text-xs">
                  {coverage.zeroRowProfiles.map((p) => (
                    <div key={p.mkh} className="flex items-center justify-between px-3 py-2">
                      <span className="font-medium text-[#0F172A]">
                        <span className="font-mono text-[#1D4ED8]">{p.mkh}</span> — {p.customerName}
                      </span>
                      <span className="text-[#64748B]">0 dòng</span>
                    </div>
                  ))}
                </div>
              )}
            </div>

            <div className="border border-[#E2E8F0] bg-white p-4">
              <div className="flex items-center justify-between gap-2">
                <h3 className="text-sm font-semibold text-[#0F172A]">
                  Khách mới trong raw chưa học hồ sơ ({coverage.unlearnedCustomers.length})
                </h3>
                {coverage.unlearnedCustomers.length > 0 && (
                  <button
                    type="button"
                    onClick={onGoToLearn}
                    className="text-xs font-medium text-[#1D4ED8] hover:underline whitespace-nowrap shrink-0"
                  >
                    Đi tới Học khách hàng
                  </button>
                )}
              </div>
              {coverage.unlearnedCustomers.length === 0 ? (
                <p className="mt-2 text-xs text-[#64748B]">
                  Tất cả khách hàng trong file raw đều đã có hồ sơ học mẫu.
                </p>
              ) : (
                <div className="mt-2 max-h-48 overflow-y-auto border border-[#E2E8F0] divide-y divide-[#E2E8F0] text-xs">
                  {coverage.unlearnedCustomers.map((c) => (
                    <div key={c.mkh} className="flex items-center justify-between px-3 py-2">
                      <span className="font-medium text-[#0F172A] truncate pr-2">
                        <span className="font-mono text-[#D97706]">{c.mkh}</span> — {c.customerName}
                      </span>
                      <span className="font-mono text-[#64748B] tabular-nums-mono whitespace-nowrap shrink-0">
                        {formatViNumber(c.rowCount)} dòng
                      </span>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}

      {/* Batch Result Banner + Summary Table */}
      {summary && zipBuffer && (
        <div className="space-y-5 border border-[#E2E8F0] bg-white p-5">
          <div className="flex flex-wrap items-center justify-between gap-4 border-b border-[#E2E8F0] pb-4">
            <div className="flex items-start gap-3">
              <CheckCircle2 className="mt-0.5 h-5 w-5 shrink-0 text-[#16A34A]" />
              <div>
                <h3 className="text-base font-bold text-[#0F172A]">
                  Đã hoàn tất xuất hàng loạt Tháng {summary.month}/{summary.year}
                </h3>
                <p className="mt-0.5 text-xs text-[#475569] tabular-nums-mono">
                  Đã đóng gói {summary.totalFilesInZip} file (.xlsx) của {summary.processedItems.length} khách hàng ·{' '}
                  <span className="text-[#16A34A] font-medium">{counts.clean} sạch lỗi</span> ·{' '}
                  <span className="text-[#D97706] font-medium">{counts.warning} có cảnh báo</span> ·{' '}
                  <span className="text-[#DC2626] font-medium">{counts.error} có lỗi công thức</span>
                </p>
              </div>
            </div>

            <button
              type="button"
              onClick={handleDownloadZip}
              className="inline-flex items-center gap-2 bg-[#0F766E] px-5 py-2.5 text-sm font-medium text-white hover:bg-teal-800 transition-colors whitespace-nowrap shrink-0"
            >
              <Download className="h-4 w-4" />
              Tải gói .zip ({summary.zipFileName})
            </button>
          </div>

          {logSaveMsg && (
            <div
              className={`border p-3 text-xs ${
                logSaveMsg.type === 'ok'
                  ? 'border-emerald-200 bg-emerald-50 text-emerald-950'
                  : 'border-red-200 bg-red-50 text-red-900'
              }`}
            >
              {logSaveMsg.text}
            </div>
          )}

          {/* Filter & Batch Log Action */}
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-4 border-b border-[#E2E8F0] text-xs font-medium">
              <button
                type="button"
                onClick={() => setStatusFilter('all')}
                className={`border-b-2 pb-2 transition-colors ${
                  statusFilter === 'all'
                    ? 'border-[#1D4ED8] text-[#1D4ED8]'
                    : 'border-transparent text-[#64748B] hover:text-[#0F172A]'
                }`}
              >
                Tất cả ({summary.processedItems.length})
              </button>
              <button
                type="button"
                onClick={() => setStatusFilter('issues')}
                className={`border-b-2 pb-2 transition-colors ${
                  statusFilter === 'issues'
                    ? 'border-[#1D4ED8] text-[#1D4ED8]'
                    : 'border-transparent text-[#64748B] hover:text-[#0F172A]'
                }`}
              >
                Có lỗi / cảnh báo ({counts.warning + counts.error})
              </button>
              <button
                type="button"
                onClick={() => setStatusFilter('clean')}
                className={`border-b-2 pb-2 transition-colors ${
                  statusFilter === 'clean'
                    ? 'border-[#1D4ED8] text-[#1D4ED8]'
                    : 'border-transparent text-[#64748B] hover:text-[#0F172A]'
                }`}
              >
                Sạch lỗi ({counts.clean})
              </button>
            </div>

            {counts.totalErrorCells > 0 && (
              <button
                type="button"
                onClick={handleSaveAllBatchErrorsToLog}
                disabled={savingLogsMkh === '__ALL__'}
                className="inline-flex items-center gap-1.5 border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#0F172A] hover:bg-slate-50 disabled:opacity-50"
              >
                <Flag className="h-3.5 w-3.5 text-[#DC2626]" />
                {savingLogsMkh === '__ALL__'
                  ? 'Đang ghi log...'
                  : `Ghi tất cả ${counts.totalErrorCells} ô lỗi vào Nhật ký sai sót`}
              </button>
            )}
          </div>

          {/* Per-customer Summary Table */}
          <div className="overflow-x-auto border border-[#E2E8F0]">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] font-semibold text-[#475569]">
                  <th className="px-3 py-2.5">MKH</th>
                  <th className="px-3 py-2.5">Tên khách hàng</th>
                  <th className="px-3 py-2.5 text-right">Số dòng</th>
                  <th className="px-3 py-2.5 text-right">Tổng phí chính</th>
                  <th className="px-3 py-2.5">Trạng thái đối soát</th>
                  <th className="px-3 py-2.5 text-right">Chi tiết</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#E2E8F0]">
                {filteredItems.length === 0 ? (
                  <tr>
                    <td colSpan={6} className="px-3 py-6 text-center text-[#64748B]">
                      Không có khách hàng nào thuộc bộ lọc đang chọn.
                    </td>
                  </tr>
                ) : (
                  filteredItems.map((item) => {
                    const isExpanded = expandedMkh === item.mkh;
                    const errCount = item.auditReport?.errorCells.length ?? 0;
                    const feeTotals = item.auditReport?.feeTotals ?? [];
                    const primaryFee = feeTotals.length > 0 ? feeTotals[feeTotals.length - 1] : null;
                    const hasDetail =
                      item.status !== 'clean' ||
                      Boolean(item.fatalError) ||
                      errCount > 0;

                    return (
                      <Fragment key={item.mkh}>
                        <tr
                          className={
                            item.status === 'error'
                              ? 'bg-red-50/40'
                              : item.status === 'warning'
                              ? 'bg-amber-50/40'
                              : 'hover:bg-slate-50'
                          }
                        >
                          <td className="whitespace-nowrap px-3 py-2.5 font-mono font-semibold text-[#1D4ED8]">
                            {item.mkh}
                          </td>
                          <td className="px-3 py-2.5 font-medium text-[#0F172A]">
                            {item.customerName}
                          </td>
                          <td className="whitespace-nowrap px-3 py-2.5 text-right font-mono tabular-nums-mono">
                            {formatViNumber(item.rowCount)}
                          </td>
                          <td className="whitespace-nowrap px-3 py-2.5 text-right font-mono tabular-nums-mono text-[#0F172A]">
                            {primaryFee ? formatViNumber(primaryFee.numericSum) : '—'}
                          </td>
                          <td className="px-3 py-2.5">
                            {item.status === 'clean' ? (
                              <span className="font-medium text-[#16A34A]">Sạch lỗi (đã đóng gói A+B)</span>
                            ) : item.status === 'warning' ? (
                              <span className="font-medium text-[#D97706]">
                                Cảnh báo:{' '}
                                {[
                                  item.nameMismatchNote ? 'lệch tên' : null,
                                  item.missingMappingCount > 0
                                    ? `thiếu ${item.missingMappingCount} cột`
                                    : null,
                                  item.auditReport && item.auditReport.bkRangeWarnings.length > 0
                                    ? 'vùng BK cố định'
                                    : null,
                                ]
                                  .filter(Boolean)
                                  .join(', ')}
                              </span>
                            ) : (
                              <span className="font-medium text-[#DC2626]">
                                {item.fatalError
                                  ? `Lỗi chạy: ${item.fatalError}`
                                  : `Có ${errCount} ô lỗi công thức`}
                              </span>
                            )}
                          </td>
                          <td className="whitespace-nowrap px-3 py-2.5 text-right">
                            {hasDetail ? (
                              <button
                                type="button"
                                onClick={() => setExpandedMkh(isExpanded ? null : item.mkh)}
                                className="font-medium text-[#1D4ED8] hover:underline"
                              >
                                {isExpanded ? 'Thu gọn' : 'Xem chi tiết'}
                              </button>
                            ) : (
                              <span className="text-[#64748B]">—</span>
                            )}
                          </td>
                        </tr>
                        {isExpanded && (
                          <tr key={`${item.mkh}-detail`} className="bg-[#F8FAFC]">
                            <td colSpan={6} className="p-4 space-y-3">
                              <div className="space-y-1 text-xs text-[#334155]">
                                {item.nameMismatchNote && (
                                  <div>
                                    <strong className="text-[#D97706]">Lệch tên:</strong>{' '}
                                    {item.nameMismatchNote}
                                  </div>
                                )}
                                {item.missingMappingCount > 0 && (
                                  <div>
                                    <strong className="text-[#D97706]">Lệch cột A:AO:</strong> Có{' '}
                                    {item.missingMappingCount} cột trong hồ sơ không tìm thấy tiêu đề tương ứng trong file raw.
                                  </div>
                                )}
                                {item.auditReport?.unsupportedFormulaWarnings.map((w, idx) => (
                                  <div key={idx}>
                                    <strong className="text-[#DC2626]">Hàm chưa hỗ trợ:</strong> {w}
                                  </div>
                                ))}
                                {item.auditReport?.bkRangeWarnings.map((w, idx) => (
                                  <div key={idx}>
                                    <strong className="text-[#D97706]">Cảnh báo BK:</strong> {w}
                                  </div>
                                ))}
                                {item.fatalError && (
                                  <div className="text-[#DC2626]">
                                    <strong>Lỗi xử lý:</strong> {item.fatalError}
                                  </div>
                                )}
                              </div>

                              {item.auditReport && item.auditReport.errorCells.length > 0 && (
                                <div className="space-y-2">
                                  <div className="flex items-center justify-between gap-2">
                                    <span className="font-semibold text-[#0F172A]">
                                      Chi tiết ô lỗi ({item.auditReport.errorCells.length} ô):
                                    </span>
                                    <button
                                      type="button"
                                      onClick={() => handleSaveCustomerErrorsToLog(item)}
                                      disabled={savingLogsMkh === item.mkh}
                                      className="inline-flex items-center gap-1.5 border border-[#CBD5E1] bg-white px-2.5 py-1 text-[11px] font-medium text-[#0F172A] hover:bg-slate-50"
                                    >
                                      <Flag className="h-3 w-3 text-[#DC2626]" />
                                      {savingLogsMkh === item.mkh
                                        ? 'Đang ghi...'
                                        : 'Ghi vào Nhật ký sai sót'}
                                    </button>
                                  </div>
                                  <div className="max-h-48 overflow-auto border border-[#E2E8F0] bg-white">
                                    <table className="w-full border-collapse text-left text-[11px]">
                                      <thead>
                                        <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] text-[#475569]">
                                          <th className="px-2.5 py-1.5">Sheet / Ô</th>
                                          <th className="px-2.5 py-1.5">Cột</th>
                                          <th className="px-2.5 py-1.5">Mã lỗi</th>
                                          <th className="px-2.5 py-1.5">Chẩn đoán</th>
                                        </tr>
                                      </thead>
                                      <tbody className="divide-y divide-[#E2E8F0]">
                                        {item.auditReport.errorCells.slice(0, 25).map((ec, idx) => (
                                          <tr key={idx}>
                                            <td className="whitespace-nowrap px-2.5 py-1.5 font-mono text-[#1D4ED8]">
                                              {ec.sheetName}!{ec.address}
                                            </td>
                                            <td className="px-2.5 py-1.5">{ec.colHeader}</td>
                                            <td className="whitespace-nowrap px-2.5 py-1.5 font-mono font-semibold text-[#DC2626]">
                                              {ec.errorValue}
                                            </td>
                                            <td className="px-2.5 py-1.5 text-[#334155]">
                                              {ec.diagnosedCause || ec.formula}
                                            </td>
                                          </tr>
                                        ))}
                                      </tbody>
                                    </table>
                                  </div>
                                </div>
                              )}
                            </td>
                          </tr>
                        )}
                      </Fragment>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}
