import { useMemo, useRef, useState } from 'react';
import { Download, Plus, Search, Trash2, Upload, AlertTriangle, CheckCircle2 } from 'lucide-react';
import type { CustomerProfile, ErrorLogEntry } from '../types/domain';
import { deleteErrorLog, saveErrorLog, importFullBackup } from '../storage/indexedDb';
import { downloadJsonFile, formatViDateTime } from '../utils/download';

interface ErrorLogViewProps {
  profiles: CustomerProfile[];
  errorLogs: ErrorLogEntry[];
  onRefresh: () => Promise<void>;
  prefill?: Partial<ErrorLogEntry> | null;
  onClearPrefill?: () => void;
}

export function ErrorLogView({
  profiles,
  errorLogs,
  onRefresh,
  prefill,
  onClearPrefill,
}: ErrorLogViewProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [searchTerm, setSearchTerm] = useState('');
  const [mkh, setMkh] = useState(prefill?.mkh ?? '');
  const [customerName, setCustomerName] = useState(prefill?.customerName ?? '');
  const [sheetName, setSheetName] = useState(prefill?.sheetName ?? 'DATA BI');
  const [cellOrColumn, setCellOrColumn] = useState(prefill?.cellOrColumn ?? '');
  const [calculatedValue, setCalculatedValue] = useState(prefill?.calculatedValue ?? '');
  const [expectedValue, setExpectedValue] = useState(prefill?.expectedValue ?? '');
  const [reasonOrRule, setReasonOrRule] = useState(prefill?.reasonOrRule ?? '');
  const [feedback, setFeedback] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);

  // Sync customerName when selecting known MKH
  function handleMkhChange(val: string) {
    setMkh(val);
    const found = profiles.find((p) => p.mkh.toLowerCase() === val.trim().toLowerCase());
    if (found) {
      setCustomerName(found.customerName);
    }
  }

  const filteredLogs = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    if (!q) return errorLogs;
    return errorLogs.filter(
      (e) =>
        e.mkh.toLowerCase().includes(q) ||
        e.customerName.toLowerCase().includes(q) ||
        e.cellOrColumn.toLowerCase().includes(q) ||
        e.reasonOrRule.toLowerCase().includes(q)
    );
  }, [errorLogs, searchTerm]);

  async function handleSubmit(e: React.FormEvent) {
    e.preventDefault();
    if (!mkh.trim() || !cellOrColumn.trim() || !reasonOrRule.trim()) {
      setFeedback({
        type: 'err',
        text: 'Vui lòng nhập đầy đủ Mã khách hàng (MKH), Cột/Ô sai và Nguyên nhân hoặc Rule cần sửa.',
      });
      return;
    }

    const entry: ErrorLogEntry = {
      id: `err_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
      createdAt: new Date().toISOString(),
      mkh: mkh.trim(),
      customerName: customerName.trim() || mkh.trim(),
      sheetName: sheetName.trim() || 'DATA BI',
      cellOrColumn: cellOrColumn.trim(),
      calculatedValue: calculatedValue.trim(),
      expectedValue: expectedValue.trim(),
      reasonOrRule: reasonOrRule.trim(),
      source: prefill?.source ?? 'manual',
    };

    await saveErrorLog(entry);
    await onRefresh();
    setCellOrColumn('');
    setCalculatedValue('');
    setExpectedValue('');
    setReasonOrRule('');
    if (onClearPrefill) onClearPrefill();
    setFeedback({
      type: 'ok',
      text: `Đã ghi nhận sai sót cho khách hàng ${entry.mkh} - ${entry.customerName}.`,
    });
  }

  async function handleDelete(id: string) {
    await deleteErrorLog(id);
    setConfirmDeleteId(null);
    await onRefresh();
  }

  function handleExportJson() {
    const stamp = new Date().toISOString().slice(0, 10);
    downloadJsonFile(
      { version: 1, exportedAt: new Date().toISOString(), profiles: [], errorLogs },
      `NhatKySaiSot_${stamp}.json`
    );
  }

  async function handleImportJson(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      const logs: ErrorLogEntry[] = Array.isArray(parsed)
        ? parsed
        : Array.isArray(parsed?.errorLogs)
        ? parsed.errorLogs
        : [];
      if (logs.length === 0) {
        throw new Error('Không tìm thấy dữ liệu nhật ký sai sót hợp lệ trong tệp JSON.');
      }
      const res = await importFullBackup({ errorLogs: logs }, true);
      await onRefresh();
      setFeedback({ type: 'ok', text: `Đã nhập ${res.importedLogs} dòng nhật ký sai sót.` });
    } catch (err) {
      setFeedback({
        type: 'err',
        text: err instanceof Error ? err.message : 'Lỗi đọc file JSON nhật ký.',
      });
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  }

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4 border-b border-[#E2E8F0] pb-4">
        <div>
          <h1 className="text-xl font-bold text-[#0F172A]">Nhật ký sai sót đối soát</h1>
          <p className="mt-1 text-sm text-[#475569]">
            Lưu lại các sai lệch công thức hoặc rule tính cước theo từng MKH. Hệ thống tự đối chiếu và cảnh báo mỗi khi xuất bảng kê cho khách hàng đó.
          </p>
        </div>
        <div className="flex items-center gap-2">
          <input
            ref={fileInputRef}
            type="file"
            accept=".json,application/json"
            onChange={handleImportJson}
            className="hidden"
          />
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-2 border border-[#CBD5E1] bg-white px-3.5 py-2 text-sm font-medium text-[#0F172A] hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            <Upload className="h-4 w-4" />
            Nhập JSON
          </button>
          <button
            type="button"
            onClick={handleExportJson}
            disabled={errorLogs.length === 0}
            className="inline-flex items-center gap-2 border border-[#CBD5E1] bg-white px-3.5 py-2 text-sm font-medium text-[#0F172A] hover:bg-slate-50 disabled:opacity-50 transition-colors whitespace-nowrap shrink-0"
          >
            <Download className="h-4 w-4" />
            Xuất JSON
          </button>
        </div>
      </div>

      {/* Form ghi nhận sai sót */}
      <form onSubmit={handleSubmit} className="border border-[#E2E8F0] bg-white p-5">
        <h2 className="text-base font-semibold text-[#0F172A]">Ghi nhận sai sót mới</h2>
        <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-3">
          <div>
            <label className="block text-xs font-medium text-[#475569]">
              Mã khách hàng (MKH) <span className="text-[#DC2626]">*</span>
            </label>
            <input
              type="text"
              list="known-mkh-list"
              value={mkh}
              onChange={(e) => handleMkhChange(e.target.value)}
              placeholder="Ví dụ: KH001"
              className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
            />
            <datalist id="known-mkh-list">
              {profiles.map((p) => (
                <option key={p.mkh} value={p.mkh}>
                  {p.mkh} - {p.customerName}
                </option>
              ))}
            </datalist>
          </div>
          <div>
            <label className="block text-xs font-medium text-[#475569]">Tên khách hàng</label>
            <input
              type="text"
              value={customerName}
              onChange={(e) => setCustomerName(e.target.value)}
              placeholder="Tên khách hàng"
              className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
            />
          </div>
          <div className="grid grid-cols-2 gap-3">
            <div>
              <label className="block text-xs font-medium text-[#475569]">Sheet</label>
              <input
                type="text"
                value={sheetName}
                onChange={(e) => setSheetName(e.target.value)}
                placeholder="DATA BI / BK"
                className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-[#475569]">
                Cột / Ô <span className="text-[#DC2626]">*</span>
              </label>
              <input
                type="text"
                value={cellOrColumn}
                onChange={(e) => setCellOrColumn(e.target.value)}
                placeholder="Ví dụ: AP12 / Cột AQ"
                className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
              />
            </div>
          </div>

          <div>
            <label className="block text-xs font-medium text-[#475569]">Giá trị app tính</label>
            <input
              type="text"
              value={calculatedValue}
              onChange={(e) => setCalculatedValue(e.target.value)}
              placeholder="Ví dụ: #N/A hoặc 1.250.000"
              className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
            />
          </div>
          <div>
            <label className="block text-xs font-medium text-[#475569]">Giá trị đúng</label>
            <input
              type="text"
              value={expectedValue}
              onChange={(e) => setExpectedValue(e.target.value)}
              placeholder="Ví dụ: 1.400.000"
              className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm font-mono text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
            />
          </div>
          <div>
            <label className="block text-xs font-medium text-[#475569]">
              Nguyên nhân hoặc rule cần sửa <span className="text-[#DC2626]">*</span>
            </label>
            <input
              type="text"
              value={reasonOrRule}
              onChange={(e) => setReasonOrRule(e.target.value)}
              placeholder="Ví dụ: Tuyến mới chưa có trong sheet route, hoặc công thức thiếu $"
              className="mt-1 w-full border border-[#CBD5E1] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:outline-none"
            />
          </div>
        </div>

        <div className="mt-4 flex flex-wrap items-center justify-between gap-3">
          {feedback ? (
            <div
              className={`flex items-center gap-2 text-sm ${
                feedback.type === 'ok' ? 'text-[#16A34A]' : 'text-[#DC2626]'
              }`}
            >
              {feedback.type === 'ok' ? (
                <CheckCircle2 className="h-4 w-4 shrink-0" />
              ) : (
                <AlertTriangle className="h-4 w-4 shrink-0" />
              )}
              <span>{feedback.text}</span>
            </div>
          ) : (
            <span />
          )}
          <button
            type="submit"
            className="inline-flex items-center gap-2 bg-[#1D4ED8] px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
          >
            <Plus className="h-4 w-4" />
            Lưu vào nhật ký
          </button>
        </div>
      </form>

      {/* Danh sách nhật ký */}
      <div className="border border-[#E2E8F0] bg-white">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-[#E2E8F0] px-5 py-3.5">
          <div className="text-sm font-semibold text-[#0F172A]">
            Lịch sử sai sót đã ghi nhận ({filteredLogs.length})
          </div>
          <div className="relative w-full max-w-xs">
            <Search className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-[#64748B]" />
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="Tìm theo MKH, tên khách, cột, nguyên nhân..."
              className="w-full border border-[#CBD5E1] bg-[#F8FAFC] py-1.5 pl-9 pr-3 text-sm text-[#0F172A] focus:border-[#1D4ED8] focus:bg-white focus:outline-none"
            />
          </div>
        </div>

        {filteredLogs.length === 0 ? (
          <div className="p-8 text-center text-sm text-[#475569]">
            {errorLogs.length === 0
              ? 'Chưa có sai sót nào được ghi nhận. Khi phát hiện kết quả lệch ở bước Tự kiểm tra hoặc Xuất bảng kê, bạn có thể đánh dấu lưu tại đây.'
              : 'Không tìm thấy dòng nhật ký nào khớp từ khóa tìm kiếm.'}
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-sm">
              <thead>
                <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] text-xs font-semibold text-[#475569]">
                  <th className="px-4 py-2.5">Ngày ghi</th>
                  <th className="px-4 py-2.5">Khách hàng</th>
                  <th className="px-4 py-2.5">Sheet / Ô-Cột</th>
                  <th className="px-4 py-2.5 text-right">App tính</th>
                  <th className="px-4 py-2.5 text-right">Giá trị đúng</th>
                  <th className="px-4 py-2.5">Nguyên nhân / Rule cần sửa</th>
                  <th className="px-4 py-2.5 text-right">Thao tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#E2E8F0]">
                {filteredLogs.map((entry) => (
                  <tr key={entry.id} className="hover:bg-slate-50/70">
                    <td className="whitespace-nowrap px-4 py-3 text-xs text-[#475569] tabular-nums-mono">
                      {formatViDateTime(entry.createdAt)}
                    </td>
                    <td className="px-4 py-3">
                      <div className="font-medium text-[#0F172A]">{entry.customerName}</div>
                      <div className="text-xs text-[#64748B] tabular-nums-mono">{entry.mkh}</div>
                    </td>
                    <td className="whitespace-nowrap px-4 py-3 text-xs">
                      <span className="text-[#475569]">{entry.sheetName}</span>
                      <span className="mx-1 text-[#94A3B8]">/</span>
                      <span className="font-mono font-medium text-[#0F172A]">{entry.cellOrColumn}</span>
                    </td>
                    <td className="whitespace-nowrap px-4 py-3 text-right font-mono text-xs text-[#DC2626] tabular-nums-mono">
                      {entry.calculatedValue || '—'}
                    </td>
                    <td className="whitespace-nowrap px-4 py-3 text-right font-mono text-xs text-[#16A34A] tabular-nums-mono">
                      {entry.expectedValue || '—'}
                    </td>
                    <td className="max-w-md px-4 py-3 text-sm text-[#1E293B]">
                      {entry.reasonOrRule}
                    </td>
                    <td className="whitespace-nowrap px-4 py-3 text-right">
                      {confirmDeleteId === entry.id ? (
                        <div className="inline-flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => handleDelete(entry.id)}
                            className="bg-[#DC2626] px-2.5 py-1 text-xs font-medium text-white hover:bg-red-700"
                          >
                            Xóa
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(null)}
                            className="border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs text-[#475569]"
                          >
                            Hủy
                          </button>
                        </div>
                      ) : (
                        <button
                          type="button"
                          onClick={() => setConfirmDeleteId(entry.id)}
                          className="inline-flex items-center gap-1 text-xs text-[#64748B] hover:text-[#DC2626]"
                          title="Xóa ghi nhận"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                          Xóa
                        </button>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
