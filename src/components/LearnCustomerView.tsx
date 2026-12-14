import { useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  FileSpreadsheet,
  Upload,
  ChevronRight,
  RotateCcw,
} from 'lucide-react';
import type { CustomerProfile, SplitRule, WorkbookPreview } from '../types/domain';
import {
  analyzeCustomerProfile,
  getSheetHeaderPreview,
  inspectWorkbookForLearning,
  splitMkhAndName,
} from '../engine/excelLearn';
import { saveProfile } from '../storage/indexedDb';
import { formatViNumber, isDashOrEmptyValue } from '../engine/formulaUtils';

interface LearnCustomerViewProps {
  existingProfiles: CustomerProfile[];
  onProfileSaved: (profile: CustomerProfile) => Promise<void>;
  onGoToProfiles: () => void;
}

export function LearnCustomerView({
  existingProfiles,
  onProfileSaved,
  onGoToProfiles,
}: LearnCustomerViewProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [fileBuffer, setFileBuffer] = useState<ArrayBuffer | null>(null);
  const [preview, setPreview] = useState<WorkbookPreview | null>(null);

  const [dataBiSheet, setDataBiSheet] = useState('');
  const [bkSheet, setBkSheet] = useState('');
  const [headerRow, setHeaderRow] = useState(1);
  const [dataStartRow, setDataStartRow] = useState(2);

  const [isCombinedCol, setIsCombinedCol] = useState(false);
  const [mkhColIndex, setMkhColIndex] = useState<number>(0);
  const [nameColIndex, setNameColIndex] = useState<number>(0);
  const [delimiter, setDelimiter] = useState(' - ');
  const [mkhPosition, setMkhPosition] = useState<'first' | 'second'>('first');

  const [learnedDraft, setLearnedDraft] = useState<CustomerProfile | null>(null);
  const [expandedInconsistentCol, setExpandedInconsistentCol] = useState<number | null>(null);

  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [savedSuccessMkh, setSavedSuccessMkh] = useState<string | null>(null);

  function resetAll() {
    setFileBuffer(null);
    setPreview(null);
    setDataBiSheet('');
    setBkSheet('');
    setHeaderRow(1);
    setDataStartRow(2);
    setIsCombinedCol(false);
    setMkhColIndex(0);
    setNameColIndex(0);
    setDelimiter(' - ');
    setMkhPosition('first');
    setLearnedDraft(null);
    setExpandedInconsistentCol(null);
    setErrorMsg(null);
    setSavedSuccessMkh(null);
    if (fileInputRef.current) fileInputRef.current.value = '';
  }

  async function handleFileUpload(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setErrorMsg(null);
    setLearnedDraft(null);
    setSavedSuccessMkh(null);

    try {
      const buf = await file.arrayBuffer();
      const wbPreview = await inspectWorkbookForLearning(buf, file.name);
      setFileBuffer(buf);
      setPreview(wbPreview);
      setDataBiSheet(wbPreview.defaultDataBiSheet);
      setBkSheet(wbPreview.defaultBkSheet);
      setHeaderRow(wbPreview.detectedHeaderRow);
      setDataStartRow(wbPreview.detectedDataStartRow);
      setMkhColIndex(0);
      setNameColIndex(0);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Không thể đọc file Excel.');
    } finally {
      setLoading(false);
    }
  }

  async function refreshPreviewRows(
    nextSheet: string,
    nextHeaderRow: number,
    nextDataStartRow: number
  ) {
    if (!fileBuffer || !preview) return;
    const safeHeader = Math.max(1, nextHeaderRow);
    const safeStart = Math.max(safeHeader + 1, nextDataStartRow);
    setDataBiSheet(nextSheet);
    setHeaderRow(safeHeader);
    setDataStartRow(safeStart);

    try {
      const refreshed = await getSheetHeaderPreview(
        fileBuffer,
        nextSheet,
        safeHeader,
        safeStart
      );
      setPreview({
        ...preview,
        previewRows: refreshed.previewRows,
        headerCandidates: refreshed.headerCandidates,
      });
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Lỗi cập nhật xem trước sheet.');
    }
  }

  async function handleAnalyze() {
    if (!fileBuffer || !preview) return;
    setErrorMsg(null);

    if (!dataBiSheet || !bkSheet) {
      setErrorMsg('Vui lòng chọn đầy đủ sheet DATA BI và sheet BK.');
      return;
    }
    if (dataBiSheet === bkSheet) {
      setErrorMsg('Sheet dữ liệu (DATA BI) và sheet bảng kê (BK) không thể trùng nhau.');
      return;
    }
    if (mkhColIndex < 1 || mkhColIndex > 41) {
      setErrorMsg('Vui lòng chọn rõ cột chứa Mã khách hàng (MKH) trong vùng A:AO.');
      return;
    }
    if (!isCombinedCol && (nameColIndex < 1 || nameColIndex > 41)) {
      setErrorMsg('Vui lòng chọn rõ cột chứa Tên khách hàng trong vùng A:AO.');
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
      const profile = await analyzeCustomerProfile(fileBuffer, preview.fileName, {
        dataBiSheetName: dataBiSheet,
        bkSheetName: bkSheet,
        headerRow,
        dataStartRow,
        mkhColIndex,
        nameColIndex: isCombinedCol ? mkhColIndex : nameColIndex,
        splitRule,
      });
      setLearnedDraft(profile);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Lỗi phân tích công thức file mẫu.');
    } finally {
      setLoading(false);
    }
  }

  async function handleConfirmSave() {
    if (!learnedDraft) return;
    setLoading(true);
    setErrorMsg(null);
    try {
      await saveProfile(learnedDraft);
      await onProfileSaved(learnedDraft);
      setSavedSuccessMkh(learnedDraft.mkh);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Không thể lưu hồ sơ vào IndexedDB.');
    } finally {
      setLoading(false);
    }
  }

  // Live split preview when combined column is selected
  const splitPreviewSamples = (() => {
    if (!preview || !isCombinedCol || mkhColIndex < 1) return [];
    const cand = preview.headerCandidates.find((c) => c.colIndex === mkhColIndex);
    if (!cand) return [];
    return cand.sampleValues.slice(0, 3).map((raw) => ({
      raw,
      ...splitMkhAndName(raw, '', { mode: 'combined', delimiter, mkhPosition }),
    }));
  })();

  const existingDuplicate = learnedDraft
    ? existingProfiles.find((p) => p.mkh === learnedDraft.mkh)
    : undefined;

  // Check across existing profiles for 1 name -> multiple MKHs
  const crossProfileNameConflicts = learnedDraft
    ? existingProfiles.filter(
        (p) =>
          p.mkh !== learnedDraft.mkh &&
          p.customerName.trim().toLowerCase() === learnedDraft.customerName.trim().toLowerCase()
      )
    : [];

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4 border-b border-[#E2E8F0] pb-4">
        <div>
          <h1 className="text-xl font-bold text-[#0F172A]">Học hồ sơ khách hàng mới</h1>
          <p className="mt-1 text-sm text-[#475569]">
            Tải lên 1 file Excel tháng trước đã hoàn chỉnh công thức của 1 khách hàng để hệ thống đọc cấu trúc DATA BI (A:AO và từ AP trở đi), các sheet tham chiếu và mẫu bảng kê BK.
          </p>
        </div>
        {preview && (
          <button
            type="button"
            onClick={resetAll}
            className="inline-flex items-center gap-2 border border-[#CBD5E1] bg-white px-3.5 py-2 text-sm font-medium text-[#0F172A] hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            <RotateCcw className="h-4 w-4" />
            Chọn file khác
          </button>
        )}
      </div>

      {errorMsg && (
        <div className="flex items-start gap-2.5 border border-red-200 bg-red-50 p-4 text-sm text-red-900">
          <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#DC2626]" />
          <span>{errorMsg}</span>
        </div>
      )}

      {savedSuccessMkh && (
        <div className="flex flex-wrap items-center justify-between gap-4 border border-emerald-200 bg-emerald-50 p-4 text-sm text-emerald-950">
          <div className="flex items-center gap-2.5">
            <CheckCircle2 className="h-5 w-5 shrink-0 text-[#16A34A]" />
            <span>
              Đã lưu hồ sơ khách hàng <strong className="font-mono">{savedSuccessMkh}</strong> vào bộ nhớ trình duyệt.
            </span>
          </div>
          <button
            type="button"
            onClick={onGoToProfiles}
            className="inline-flex items-center gap-1.5 bg-[#16A34A] px-3.5 py-1.5 text-sm font-medium text-white hover:bg-emerald-700 whitespace-nowrap shrink-0"
          >
            Xem hồ sơ & Tự kiểm tra
            <ChevronRight className="h-4 w-4" />
          </button>
        </div>
      )}

      {/* Step 1: Upload file */}
      {!preview && (
        <div className="border border-dashed border-[#CBD5E1] bg-white p-10 text-center">
          <FileSpreadsheet className="mx-auto h-10 w-10 text-[#1D4ED8]" />
          <h2 className="mt-3 text-base font-semibold text-[#0F172A]">
            Chọn file Excel (.xlsx) tháng trước của 1 khách hàng
          </h2>
          <p className="mx-auto mt-1 max-w-xl text-sm text-[#475569]">
            File cần có sheet DATA BI (A:AO là dữ liệu thô, từ AP trở đi là công thức tính cước), các sheet bảng giá/tuyến tham chiếu và sheet mẫu BK.
          </p>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx"
            onChange={handleFileUpload}
            className="hidden"
          />
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            disabled={loading}
            className="mt-5 inline-flex items-center gap-2 bg-[#1D4ED8] px-5 py-2.5 text-sm font-medium text-white hover:bg-blue-800 disabled:opacity-50 transition-colors"
          >
            <Upload className="h-4 w-4" />
            {loading ? 'Đang đọc cấu trúc file...' : 'Tải lên file Excel mẫu'}
          </button>
        </div>
      )}

      {/* Step 2: Confirm sheets, header row, MKH & Name columns */}
      {preview && !learnedDraft && (
        <div className="space-y-6">
          <div className="border border-[#E2E8F0] bg-white p-5">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E2E8F0] pb-3">
              <div>
                <h2 className="text-base font-semibold text-[#0F172A]">
                  01. Xác nhận sheet và dòng tiêu đề DATA BI
                </h2>
                <p className="text-xs text-[#475569]">
                  Tệp đang đọc: <span className="font-mono text-[#0F172A]">{preview.fileName}</span> · {preview.sheetNames.length} sheet
                </p>
              </div>
            </div>

            <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-4">
              <div>
                <label className="block text-xs font-medium text-[#475569]">Sheet dữ liệu (DATA BI)</label>
                <select
                  value={dataBiSheet}
                  onChange={(e) => refreshPreviewRows(e.target.value, headerRow, dataStartRow)}
                  className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
                >
                  {preview.sheetNames.map((name) => (
                    <option key={name} value={name}>
                      {name}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-[#475569]">Sheet bảng kê (BK)</label>
                <select
                  value={bkSheet}
                  onChange={(e) => setBkSheet(e.target.value)}
                  className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
                >
                  {preview.sheetNames.map((name) => (
                    <option key={name} value={name}>
                      {name}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-[#475569]">
                  Dòng tiêu đề cột (A:AO)
                </label>
                <input
                  type="number"
                  min={1}
                  max={50}
                  value={headerRow}
                  onChange={(e) => {
                    const nextH = parseInt(e.target.value, 10) || 1;
                    refreshPreviewRows(dataBiSheet, nextH, Math.max(nextH + 1, dataStartRow));
                  }}
                  className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-[#475569]">
                  Dòng dữ liệu đầu tiên
                </label>
                <input
                  type="number"
                  min={headerRow + 1}
                  max={60}
                  value={dataStartRow}
                  onChange={(e) => {
                    const nextS = parseInt(e.target.value, 10) || headerRow + 1;
                    refreshPreviewRows(dataBiSheet, headerRow, nextS);
                  }}
                  className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
                />
              </div>
            </div>

            {/* Preview first rows of DATA BI A:AO */}
            <div className="mt-4">
              <div className="mb-2 flex items-center justify-between text-xs text-[#475569]">
                <span>Xem trước các dòng đầu của sheet "{dataBiSheet}" (bấm vào số dòng để chọn làm dòng tiêu đề)</span>
                <span>Hiển thị tối đa 10 cột đầu để đối chiếu nhanh</span>
              </div>
              <div className="max-h-56 overflow-auto border border-[#E2E8F0]">
                <table className="w-full border-collapse text-left text-xs">
                  <tbody>
                    {preview.previewRows.slice(0, 12).map((r) => {
                      const isHeader = r.rowNumber === headerRow;
                      const isStart = r.rowNumber === dataStartRow;
                      return (
                        <tr
                          key={r.rowNumber}
                          onClick={() => refreshPreviewRows(dataBiSheet, r.rowNumber, r.rowNumber + 1)}
                          className={`cursor-pointer border-b border-[#E2E8F0] ${
                            isHeader
                              ? 'bg-blue-50 font-semibold text-[#1D4ED8]'
                              : isStart
                              ? 'bg-emerald-50/70 text-[#0F172A]'
                              : 'hover:bg-slate-50 text-[#334155]'
                          }`}
                        >
                          <td className="sticky left-0 border-r border-[#E2E8F0] bg-inherit px-2.5 py-1.5 font-mono whitespace-nowrap">
                            Dòng {r.rowNumber}
                            {isHeader ? ' (Tiêu đề)' : isStart ? ' (Dữ liệu đầu)' : ''}
                          </td>
                          {r.cells.slice(0, 12).map((val, idx) => (
                            <td key={idx} className="max-w-[160px] truncate border-r border-[#E2E8F0] px-2.5 py-1.5">
                              {val || '—'}
                            </td>
                          ))}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          {/* Identify MKH & Name columns */}
          <div className="border border-[#E2E8F0] bg-white p-5">
            <h2 className="text-base font-semibold text-[#0F172A]">
              02. Xác định cột Mã khách hàng (MKH) và Tên khách hàng trong vùng A:AO
            </h2>
            <p className="mt-1 text-xs text-[#475569]">
              Hệ thống không tự đoán cột định danh. Vui lòng chọn chính xác cột chứa MKH và Tên khách hàng.
            </p>

            <label className="mt-4 inline-flex items-center gap-2 text-sm text-[#0F172A]">
              <input
                type="checkbox"
                checked={isCombinedCol}
                onChange={(e) => setIsCombinedCol(e.target.checked)}
                className="h-4 w-4 accent-[#1D4ED8]"
              />
              MKH và Tên khách hàng nằm chung trong 1 cột
            </label>

            <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2">
              <div>
                <label className="block text-xs font-medium text-[#475569]">
                  {isCombinedCol ? 'Cột chứa chung (MKH + Tên khách hàng)' : 'Cột Mã khách hàng (MKH)'}{' '}
                  <span className="text-[#DC2626]">*</span>
                </label>
                <select
                  value={mkhColIndex}
                  onChange={(e) => setMkhColIndex(Number(e.target.value))}
                  className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
                >
                  <option value={0}>-- Chọn cột trong A:AO --</option>
                  {preview.headerCandidates.map((c) => (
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
                    className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
                  >
                    <option value={0}>-- Chọn cột trong A:AO --</option>
                    {preview.headerCandidates.map((c) => (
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
                    <label className="block text-xs font-medium text-[#475569]">
                      Ký tự phân cách <span className="text-[#DC2626]">*</span>
                    </label>
                    <input
                      type="text"
                      value={delimiter}
                      onChange={(e) => setDelimiter(e.target.value)}
                      placeholder="VD:  -  hoặc _"
                      className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-[#475569]">Vị trí MKH</label>
                    <select
                      value={mkhPosition}
                      onChange={(e) => setMkhPosition(e.target.value as 'first' | 'second')}
                      className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
                    >
                      <option value="first">MKH đứng trước (MKH - Tên)</option>
                      <option value="second">MKH đứng sau (Tên - MKH)</option>
                    </select>
                  </div>
                </div>
              )}
            </div>

            {isCombinedCol && splitPreviewSamples.length > 0 && (
              <div className="mt-4 border border-[#E2E8F0] bg-[#F8FAFC] p-3 text-xs">
                <div className="font-semibold text-[#0F172A]">Xem trước kết quả tách MKH và Tên:</div>
                <div className="mt-1.5 space-y-1">
                  {splitPreviewSamples.map((sp, i) => (
                    <div key={i} className="flex flex-wrap items-center gap-3 font-mono">
                      <span className="text-[#475569]">Gốc: "{sp.raw}"</span>
                      <span>→</span>
                      <span className="text-[#1D4ED8]">MKH: "{sp.mkh || '—'}"</span>
                      <span className="text-[#0F172A]">Tên: "{sp.name || '—'}"</span>
                      {sp.splitFailed && (
                        <span className="font-sans text-[#DC2626]">Không tách được</span>
                      )}
                    </div>
                  ))}
                </div>
              </div>
            )}

            <div className="mt-5 flex justify-end">
              <button
                type="button"
                onClick={handleAnalyze}
                disabled={loading}
                className="inline-flex items-center gap-2 bg-[#1D4ED8] px-5 py-2.5 text-sm font-medium text-white hover:bg-blue-800 disabled:opacity-50 transition-colors"
              >
                {loading ? 'Đang phân tích công thức...' : 'Phân tích & Tạo báo cáo đã học'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Step 3: Báo cáo đã học */}
      {learnedDraft && (
        <div className="space-y-6">
          <div className="border border-[#E2E8F0] bg-white p-5">
            <div className="flex flex-wrap items-start justify-between gap-4 border-b border-[#E2E8F0] pb-4">
              <div>
                <h2 className="text-lg font-bold text-[#0F172A]">
                  Báo cáo đã học: {learnedDraft.mkh} - {learnedDraft.customerName}
                </h2>
                <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-[#475569]">
                  <span>File: {learnedDraft.sourceFileName}</span>
                  <span>·</span>
                  <span>DATA BI: {learnedDraft.rawRowCountInLearnedFile} dòng (tiêu đề dòng {learnedDraft.dataBiHeaderRow})</span>
                  <span>·</span>
                  <span>{learnedDraft.formulaColumns.length} cột công thức (AP+)</span>
                  <span>·</span>
                  <span>
                    Sheet tham chiếu:{' '}
                    {learnedDraft.referenceSheetNames.length > 0
                      ? learnedDraft.referenceSheetNames.join(', ')
                      : 'Không có'}
                  </span>
                  <span>·</span>
                  <span>
                    Mẫu BK:{' '}
                    {learnedDraft.bkMeta.mode === 'summary'
                      ? 'Bảng tổng hợp'
                      : learnedDraft.bkMeta.mode === 'detail'
                      ? 'Bảng chi tiết từng chuyến'
                      : 'Kết hợp tổng hợp + chi tiết'}
                  </span>
                </div>
              </div>
              <button
                type="button"
                onClick={() => {
                  setLearnedDraft(null);
                  setSavedSuccessMkh(null);
                }}
                className="border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#475569] hover:text-[#0F172A] whitespace-nowrap shrink-0"
              >
                Chỉnh lại thông số cột
              </button>
            </div>

            {/* Warnings */}
            {(learnedDraft.warnings.length > 0 ||
              existingDuplicate ||
              crossProfileNameConflicts.length > 0 ||
              learnedDraft.bkMeta.fixedRangeWarnings.length > 0) && (
              <div className="mt-4 space-y-2 border border-amber-200 bg-amber-50 p-4 text-sm text-amber-950">
                <div className="flex items-center gap-2 font-semibold">
                  <AlertTriangle className="h-4 w-4 shrink-0 text-[#D97706]" />
                  <span>Lưu ý và cảnh báo phát hiện khi học hồ sơ</span>
                </div>
                <ul className="list-disc space-y-1 pl-5 text-xs leading-relaxed">
                  {existingDuplicate && (
                    <li>
                      Hồ sơ cho MKH <strong className="font-mono">{existingDuplicate.mkh}</strong> ({existingDuplicate.customerName}) đã tồn tại. Nếu bấm xác nhận lưu, hồ sơ cũ sẽ được cập nhật bằng bản mới này.
                    </li>
                  )}
                  {crossProfileNameConflicts.map((c) => (
                    <li key={c.mkh}>
                      Tên khách hàng "{learnedDraft.customerName}" cũng đang được gắn với MKH khác là <strong className="font-mono">{c.mkh}</strong>.
                    </li>
                  ))}
                  {learnedDraft.warnings.map((w, idx) => (
                    <li key={idx}>{w}</li>
                  ))}
                  {learnedDraft.bkMeta.fixedRangeWarnings.map((w, idx) => (
                    <li key={`bk-${idx}`}>{w}</li>
                  ))}
                </ul>
              </div>
            )}

            {/* 100% Self-Reconciliation & Auto-Calibration Result */}
            {learnedDraft.learningCalibration && learnedDraft.learningCalibration.totalChecked > 0 && (
              <div className="mt-5 border border-[#E2E8F0] bg-[#F8FAFC] p-4">
                <div className="flex flex-wrap items-center justify-between gap-3 border-b border-[#E2E8F0] pb-3">
                  <div>
                    <h3 className="text-sm font-semibold text-[#0F172A]">
                      Đối chiếu kết quả với file gốc & Tự dò cấu hình khớp
                    </h3>
                    <p className="mt-0.5 text-xs text-[#475569]">
                      Cấu hình áp dụng: {learnedDraft.learningCalibration.appliedConfigLabel}
                      {learnedDraft.learningCalibration.usedAutoCalibration
                        ? ' · Đã tự động hiệu chỉnh để đạt độ khớp tối ưu'
                        : ''}
                    </p>
                  </div>
                  <div className="flex items-center gap-5 text-xs tabular-nums-mono">
                    <span>
                      Đã kiểm:{' '}
                      <strong className="text-[#0F172A]">
                        {formatViNumber(learnedDraft.learningCalibration.totalChecked)}
                      </strong>
                    </span>
                    <span>
                      Khớp:{' '}
                      <strong className="text-[#16A34A]">
                        {formatViNumber(learnedDraft.learningCalibration.matchedCount)}
                      </strong>
                    </span>
                    <span>
                      Lệch:{' '}
                      <strong
                        className={
                          learnedDraft.learningCalibration.mismatchedCount > 0
                            ? 'text-[#DC2626]'
                            : 'text-[#16A34A]'
                        }
                      >
                        {formatViNumber(learnedDraft.learningCalibration.mismatchedCount)}
                      </strong>
                    </span>
                  </div>
                </div>

                {learnedDraft.learningCalibration.mismatchedCount === 0 ? (
                  <div className="mt-3 flex items-center gap-2 text-xs font-medium text-[#16A34A]">
                    <CheckCircle2 className="h-4 w-4 shrink-0" />
                    <span>
                      Khớp 100% ({formatViNumber(learnedDraft.learningCalibration.matchedCount)}/
                      {formatViNumber(learnedDraft.learningCalibration.totalChecked)} ô công thức) với kết quả lưu trong file Excel mẫu.
                    </span>
                  </div>
                ) : (
                  <div className="mt-3 max-h-64 overflow-auto border border-red-200 bg-white">
                    <table className="w-full border-collapse text-left text-xs">
                      <thead>
                        <tr className="border-b border-red-200 bg-red-50 font-semibold text-red-950">
                          <th className="px-3 py-2">Sheet · Ô</th>
                          <th className="px-3 py-2">Công thức</th>
                          <th className="px-3 py-2 text-right">Kết quả gốc</th>
                          <th className="px-3 py-2 text-right">App tính</th>
                          <th className="px-3 py-2">Chẩn đoán nguyên nhân</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-red-100">
                        {learnedDraft.learningCalibration.sampleMismatches.map((m, idx) => (
                          <tr key={idx}>
                            <td className="whitespace-nowrap px-3 py-2 font-mono text-[#0F172A]">
                              {m.sheetName} · {m.address}
                            </td>
                            <td className="max-w-xs break-all px-3 py-2 font-mono text-[#334155]">
                              {m.formula}
                            </td>
                            <td className="whitespace-nowrap px-3 py-2 text-right font-mono text-[#16A34A] tabular-nums-mono">
                              {isDashOrEmptyValue(m.expectedValue) ? (
                                <span>
                                  0{' '}
                                  <span className="text-[#64748B]">
                                    (gốc: {String(m.expectedValue ?? '').trim() || '—'})
                                  </span>
                                </span>
                              ) : (
                                formatViNumber(m.expectedValue)
                              )}
                            </td>
                            <td className="whitespace-nowrap px-3 py-2 text-right font-mono text-[#DC2626] tabular-nums-mono">
                              {formatViNumber(m.calculatedValue)}
                            </td>
                            <td className="max-w-xs px-3 py-2 text-[#334155]">
                              <div className="font-medium text-[#0F172A]">{m.diagnosedCause}</div>
                              <div className="mt-0.5 text-[#64748B]">{m.suggestedRule}</div>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* Formula Columns Table */}
            <div className="mt-5">
              <h3 className="text-sm font-semibold text-[#0F172A]">
                Chi tiết các cột công thức từ AP trở đi
              </h3>
              {learnedDraft.formulaColumns.length === 0 ? (
                <div className="mt-2 border border-amber-200 bg-amber-50 p-4 text-sm text-amber-900">
                  Không phát hiện cột công thức nào từ cột AP trở đi trong sheet "{learnedDraft.dataBiSheetName}".
                </div>
              ) : (
                <div className="mt-2 overflow-x-auto border border-[#E2E8F0]">
                  <table className="w-full border-collapse text-left text-sm">
                    <thead>
                      <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] text-xs font-semibold text-[#475569]">
                        <th className="px-3 py-2.5">Cột</th>
                        <th className="px-3 py-2.5">Tên cột</th>
                        <th className="px-3 py-2.5">Công thức dòng đầu</th>
                        <th className="px-3 py-2.5">Tính nhất quán</th>
                        <th className="px-3 py-2.5">Sheet tham chiếu</th>
                        <th className="px-3 py-2.5">Giải thích & Hàm chưa hỗ trợ</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#E2E8F0]">
                      {learnedDraft.formulaColumns.map((fc) => (
                        <tr key={fc.colIndex} className="align-top hover:bg-slate-50/70">
                          <td className="whitespace-nowrap px-3 py-2.5 font-mono text-xs font-semibold text-[#1D4ED8]">
                            {fc.colLetter}
                          </td>
                          <td className="px-3 py-2.5 font-medium text-[#0F172A]">
                            {fc.headerName}
                          </td>
                          <td className="max-w-xs break-all px-3 py-2.5 font-mono text-xs text-[#1E293B]">
                            {fc.firstRowFormula || '—'}
                          </td>
                          <td className="whitespace-nowrap px-3 py-2.5 text-xs">
                            {fc.isConsistent ? (
                              <span className="inline-flex items-center gap-1 font-medium text-[#16A34A]">
                                <CheckCircle2 className="h-3.5 w-3.5" />
                                Khớp mọi dòng
                              </span>
                            ) : (
                              <div>
                                <button
                                  type="button"
                                  onClick={() =>
                                    setExpandedInconsistentCol(
                                      expandedInconsistentCol === fc.colIndex ? null : fc.colIndex
                                    )
                                  }
                                  className="inline-flex items-center gap-1 font-medium text-[#DC2626] underline"
                                >
                                  <AlertTriangle className="h-3.5 w-3.5" />
                                  Lệch {fc.inconsistentRows.length} dòng
                                </button>
                                {expandedInconsistentCol === fc.colIndex && (
                                  <div className="mt-2 max-w-xs space-y-1 border border-red-200 bg-red-50 p-2 text-[11px] text-red-900">
                                    {fc.inconsistentRows.slice(0, 10).map((ir, idx) => (
                                      <div key={idx} className="break-all">
                                        <strong>Dòng {ir.rowNumber}:</strong> {ir.reason}
                                        {ir.formula ? ` (${ir.formula})` : ''}
                                      </div>
                                    ))}
                                    {fc.inconsistentRows.length > 10 && (
                                      <div>... và {fc.inconsistentRows.length - 10} dòng khác.</div>
                                    )}
                                  </div>
                                )}
                              </div>
                            )}
                          </td>
                          <td className="px-3 py-2.5 text-xs text-[#475569]">
                            {fc.referencedSheets.length > 0
                              ? fc.referencedSheets.join(', ')
                              : 'Nội bộ'}
                          </td>
                          <td className="max-w-sm px-3 py-2.5 text-xs text-[#334155]">
                            <div>{fc.vietnameseExplanation}</div>
                            {fc.unsupportedFunctions.length > 0 && (
                              <div className="mt-1 font-medium text-[#DC2626]">
                                Hàm chưa hỗ trợ: {fc.unsupportedFunctions.join(', ')}
                              </div>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>

            <div className="mt-6 flex flex-wrap items-center justify-between gap-4 border-t border-[#E2E8F0] pt-4">
              <p className="text-xs text-[#475569]">
                Hồ sơ chỉ được lưu vào trình duyệt sau khi bạn kiểm tra báo cáo và bấm xác nhận.
              </p>
              <button
                type="button"
                onClick={handleConfirmSave}
                disabled={loading}
                className="inline-flex items-center gap-2 bg-[#1D4ED8] px-5 py-2.5 text-sm font-medium text-white hover:bg-blue-800 disabled:opacity-50 transition-colors whitespace-nowrap shrink-0"
              >
                <CheckCircle2 className="h-4 w-4" />
                {existingDuplicate ? 'Xác nhận cập nhật hồ sơ' : 'Xác nhận & Lưu hồ sơ'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
