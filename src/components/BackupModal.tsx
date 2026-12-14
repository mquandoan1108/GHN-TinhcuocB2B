import { useRef, useState } from 'react';
import { Download, Upload, X, AlertTriangle, CheckCircle2 } from 'lucide-react';
import { exportFullBackup, importFullBackup } from '../storage/indexedDb';
import { downloadJsonFile } from '../utils/download';
import type { BackupPayload } from '../types/domain';

interface BackupModalProps {
  isOpen: boolean;
  onClose: () => void;
  profileCount: number;
  errorLogCount: number;
  onDataChanged: () => Promise<void>;
}

export function BackupModal({
  isOpen,
  onClose,
  profileCount,
  errorLogCount,
  onDataChanged,
}: BackupModalProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [overwriteExisting, setOverwriteExisting] = useState(true);
  const [statusMsg, setStatusMsg] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);
  const [busy, setBusy] = useState(false);

  if (!isOpen) return null;

  async function handleExportAll() {
    setBusy(true);
    setStatusMsg(null);
    try {
      const payload = await exportFullBackup();
      const stamp = new Date().toISOString().slice(0, 10);
      downloadJsonFile(payload, `DoiSoatBangKe_SaoLuu_${stamp}.json`);
      setStatusMsg({
        type: 'ok',
        text: `Đã xuất ${payload.profiles.length} hồ sơ khách hàng và ${payload.errorLogs.length} dòng nhật ký sai sót.`,
      });
    } catch (err) {
      setStatusMsg({
        type: 'err',
        text: err instanceof Error ? err.message : 'Không thể xuất file sao lưu.',
      });
    } finally {
      setBusy(false);
    }
  }

  async function handleFileSelect(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    setBusy(true);
    setStatusMsg(null);
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as Partial<BackupPayload>;
      if (!parsed || (!Array.isArray(parsed.profiles) && !Array.isArray(parsed.errorLogs))) {
        throw new Error('File JSON không đúng định dạng sao lưu của Đối soát bảng kê.');
      }
      const res = await importFullBackup(parsed, overwriteExisting);
      await onDataChanged();
      setStatusMsg({
        type: 'ok',
        text: `Đã nhập ${res.importedProfiles} hồ sơ khách và ${res.importedLogs} dòng nhật ký.`,
      });
    } catch (err) {
      setStatusMsg({
        type: 'err',
        text: err instanceof Error ? err.message : 'Không thể đọc file JSON.',
      });
    } finally {
      setBusy(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  }

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="backup-modal-title"
    >
      <div className="w-full max-w-lg border border-[#E2E8F0] bg-white p-6">
        <div className="flex items-start justify-between gap-4 border-b border-[#E2E8F0] pb-4">
          <div>
            <h2 id="backup-modal-title" className="text-lg font-semibold text-[#0F172A]">
              Sao lưu và khôi phục dữ liệu cục bộ
            </h2>
            <p className="mt-1 text-sm text-[#475569]">
              Hiện có {profileCount} hồ sơ khách hàng · {errorLogCount} ghi nhận nhật ký trong IndexedDB
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-[#475569] hover:bg-slate-100 hover:text-[#0F172A] transition-colors"
            aria-label="Đóng hộp thoại"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        <div className="mt-5 space-y-5">
          <div className="border border-[#E2E8F0] bg-[#F8FAFC] p-4">
            <h3 className="text-sm font-semibold text-[#0F172A]">Xuất tệp sao lưu JSON</h3>
            <p className="mt-1 text-xs leading-relaxed text-[#475569]">
              Lưu toàn bộ hồ sơ khách hàng (bao gồm file mẫu, công thức đã học) và nhật ký sai sót thành 1 tệp JSON để sao lưu hoặc chuyển máy.
            </p>
            <button
              type="button"
              onClick={handleExportAll}
              disabled={busy}
              className="mt-3 inline-flex items-center gap-2 bg-[#1D4ED8] px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 disabled:opacity-50 transition-colors whitespace-nowrap shrink-0"
            >
              <Download className="h-4 w-4" />
              Xuất toàn bộ JSON
            </button>
          </div>

          <div className="border border-[#E2E8F0] bg-[#F8FAFC] p-4">
            <h3 className="text-sm font-semibold text-[#0F172A]">Nhập tệp sao lưu JSON</h3>
            <label className="mt-2 flex items-center gap-2 text-xs text-[#334155]">
              <input
                type="checkbox"
                checked={overwriteExisting}
                onChange={(e) => setOverwriteExisting(e.target.checked)}
                className="h-4 w-4 accent-[#1D4ED8]"
              />
              Ghi đè nếu trùng Mã khách hàng (MKH) đã có
            </label>
            <input
              ref={fileInputRef}
              type="file"
              accept=".json,application/json"
              onChange={handleFileSelect}
              className="hidden"
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              disabled={busy}
              className="mt-3 inline-flex items-center gap-2 border border-[#CBD5E1] bg-white px-4 py-2 text-sm font-medium text-[#0F172A] hover:bg-slate-50 disabled:opacity-50 transition-colors whitespace-nowrap shrink-0"
            >
              <Upload className="h-4 w-4" />
              Chọn tệp JSON để khôi phục
            </button>
          </div>

          {statusMsg && (
            <div
              className={`flex items-start gap-2.5 border p-3 text-sm ${
                statusMsg.type === 'ok'
                  ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
                  : 'border-red-200 bg-red-50 text-red-900'
              }`}
            >
              {statusMsg.type === 'ok' ? (
                <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-[#16A34A]" />
              ) : (
                <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#DC2626]" />
              )}
              <span>{statusMsg.text}</span>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
