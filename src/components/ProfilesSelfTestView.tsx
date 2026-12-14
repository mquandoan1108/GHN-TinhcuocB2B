import { useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  Edit3,
  FlaskConical,
  Trash2,
  Upload,
  Flag,
} from 'lucide-react';
import type { CustomerProfile, ErrorLogEntry, SelfTestResult } from '../types/domain';
import {
  deleteProfile,
  importFullBackup,
  renameProfile,
  saveErrorLogsBatch,
} from '../storage/indexedDb';
import { runProfileSelfTest } from '../engine/excelExport';
import { describeCalcConfigVi } from '../engine/formulaEngine';
import { formatViNumber, isDashOrEmptyValue } from '../engine/formulaUtils';
import { downloadJsonFile, formatViDateTime } from '../utils/download';

interface ProfilesSelfTestViewProps {
  profiles: CustomerProfile[];
  selectedMkh: string | null;
  onSelectMkh: (mkh: string | null) => void;
  onRefresh: () => Promise<void>;
  onGoToLearn: () => void;
  onLogDiscrepancy: (prefill: Partial<ErrorLogEntry>) => void;
}

export function ProfilesSelfTestView({
  profiles,
  selectedMkh,
  onSelectMkh,
  onRefresh,
  onGoToLearn,
  onLogDiscrepancy,
}: ProfilesSelfTestViewProps) {
  const importInputRef = useRef<HTMLInputElement | null>(null);
  const activeProfile =
    profiles.find((p) => p.mkh === selectedMkh) ?? profiles[0] ?? null;

  const [editingMkh, setEditingMkh] = useState<string | null>(null);
  const [renameValue, setRenameValue] = useState('');
  const [confirmDeleteMkh, setConfirmDeleteMkh] = useState<string | null>(null);

  const [testingMkh, setTestingMkh] = useState<string | null>(null);
  const [testResult, setTestResult] = useState<SelfTestResult | null>(null);
  const [statusMsg, setStatusMsg] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);
  const [selectedGroupKeys, setSelectedGroupKeys] = useState<Set<string>>(new Set());
  const [isSavingBatch, setIsSavingBatch] = useState(false);
  const [batchSaveMsg, setBatchSaveMsg] = useState<{ type: 'ok' | 'err'; text: string } | null>(
    null
  );

  async function handleStartRename(p: CustomerProfile) {
    setEditingMkh(p.mkh);
    setRenameValue(p.customerName);
    setStatusMsg(null);
  }

  async function handleSaveRename(mkh: string) {
    if (!renameValue.trim()) return;
    await renameProfile(mkh, renameValue.trim());
    setEditingMkh(null);
    await onRefresh();
    setStatusMsg({ type: 'ok', text: `Đã đổi tên hiển thị cho MKH ${mkh}.` });
  }

  async function handleDeleteProfile(mkh: string) {
    await deleteProfile(mkh);
    setConfirmDeleteMkh(null);
    if (selectedMkh === mkh) onSelectMkh(null);
    if (testResult?.mkh === mkh) setTestResult(null);
    await onRefresh();
  }

  async function handleRunSelfTest(p: CustomerProfile) {
    setTestingMkh(p.mkh);
    setStatusMsg(null);
    setBatchSaveMsg(null);
    setTestResult(null);
    try {
      const res = await runProfileSelfTest(p);
      setTestResult(res);
      setSelectedGroupKeys(new Set(res.diagnosticGroups.map((g) => g.groupKey)));
    } catch (err) {
      setStatusMsg({
        type: 'err',
        text: err instanceof Error ? err.message : 'Lỗi chạy tự kiểm tra hồ sơ.',
      });
    } finally {
      setTestingMkh(null);
    }
  }

  function handleToggleGroup(groupKey: string) {
    setSelectedGroupKeys((prev) => {
      const next = new Set(prev);
      if (next.has(groupKey)) {
        next.delete(groupKey);
      } else {
        next.add(groupKey);
      }
      return next;
    });
  }

  async function handleSaveBatchDiagnostics() {
    if (!testResult) return;
    const selectedGroups = testResult.diagnosticGroups.filter((g) =>
      selectedGroupKeys.has(g.groupKey)
    );
    if (selectedGroups.length === 0) {
      setBatchSaveMsg({
        type: 'err',
        text: 'Vui lòng chọn ít nhất 1 nhóm chẩn đoán để ghi vào Nhật ký sai sót.',
      });
      return;
    }

    setIsSavingBatch(true);
    setBatchSaveMsg(null);
    try {
      const nowIso = new Date().toISOString();
      const entries: ErrorLogEntry[] = selectedGroups.map((g, idx) => ({
        id: `err_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`,
        createdAt: nowIso,
        mkh: testResult.mkh,
        customerName: testResult.customerName,
        sheetName: g.sheetName,
        cellOrColumn: `${g.colLabel} (${g.count} ô, mẫu ${g.sampleAddress})`,
        calculatedValue: g.sampleCalculated,
        expectedValue: g.sampleExpected,
        reasonOrRule: `${g.diagnosedCause} — ${g.suggestedRule}`,
        source: 'self_test',
      }));

      const { addedCount, skippedDuplicates } = await saveErrorLogsBatch(entries);
      await onRefresh();
      if (addedCount === 0 && skippedDuplicates > 0) {
        setBatchSaveMsg({
          type: 'ok',
          text: `Cả ${skippedDuplicates} nhóm đã chọn đều đã có sẵn trong Nhật ký sai sót (bỏ qua trùng lặp).`,
        });
      } else {
        setBatchSaveMsg({
          type: 'ok',
          text:
            skippedDuplicates > 0
              ? `Đã ghi mới ${addedCount} nhóm sai sót vào Nhật ký (bỏ qua ${skippedDuplicates} mục trùng).`
              : `Đã ghi mới ${addedCount} nhóm sai sót vào Nhật ký sai sót để cảnh báo cho các lần xuất sau.`,
        });
      }
    } catch (err) {
      setBatchSaveMsg({
        type: 'err',
        text:
          err instanceof Error
            ? err.message
            : 'Không thể ghi hàng loạt vào Nhật ký sai sót.',
      });
    } finally {
      setIsSavingBatch(false);
    }
  }

  function handleExportProfileJson(p: CustomerProfile) {
    downloadJsonFile(
      { version: 1, exportedAt: new Date().toISOString(), profiles: [p], errorLogs: [] },
      `HoSo_${p.mkh}_${new Date().toISOString().slice(0, 10)}.json`
    );
  }

  async function handleImportProfilesJson(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      const list: CustomerProfile[] = Array.isArray(parsed)
        ? parsed
        : Array.isArray(parsed?.profiles)
        ? parsed.profiles
        : parsed?.mkh
        ? [parsed]
        : [];
      if (list.length === 0) {
        throw new Error('Không tìm thấy hồ sơ khách hàng hợp lệ trong tệp JSON.');
      }
      const res = await importFullBackup({ profiles: list }, true);
      await onRefresh();
      setStatusMsg({
        type: 'ok',
        text: `Đã nhập ${res.importedProfiles} hồ sơ khách hàng.`,
      });
    } catch (err) {
      setStatusMsg({
        type: 'err',
        text: err instanceof Error ? err.message : 'Không thể đọc tệp JSON.',
      });
    } finally {
      if (importInputRef.current) importInputRef.current.value = '';
    }
  }

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4 border-b border-[#E2E8F0] pb-4">
        <div>
          <h1 className="text-xl font-bold text-[#0F172A]">Hồ sơ khách hàng & Tự kiểm tra</h1>
          <p className="mt-1 text-sm text-[#475569]">
            Quản lý các hồ sơ đã học theo Mã khách hàng (MKH) và chạy kiểm thử lại toàn bộ công thức trên chính file gốc để bảo đảm độ khớp 100%.
          </p>
        </div>
        <div className="flex items-center gap-2">
          <input
            ref={importInputRef}
            type="file"
            accept=".json,application/json"
            onChange={handleImportProfilesJson}
            className="hidden"
          />
          <button
            type="button"
            onClick={() => importInputRef.current?.click()}
            className="inline-flex items-center gap-2 border border-[#CBD5E1] bg-white px-3.5 py-2 text-sm font-medium text-[#0F172A] hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            <Upload className="h-4 w-4" />
            Nhập hồ sơ JSON
          </button>
          <button
            type="button"
            onClick={onGoToLearn}
            className="inline-flex items-center gap-2 bg-[#1D4ED8] px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
          >
            Học khách hàng mới
          </button>
        </div>
      </div>

      {statusMsg && (
        <div
          className={`flex items-start gap-2.5 border p-3.5 text-sm ${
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

      {profiles.length === 0 ? (
        <div className="border border-[#E2E8F0] bg-white p-10 text-center">
          <h2 className="text-base font-semibold text-[#0F172A]">Chưa có hồ sơ khách hàng nào</h2>
          <p className="mt-1 text-sm text-[#475569]">
            Hãy tải lên file Excel mẫu của một khách hàng ở mục Học khách hàng hoặc nhập tệp sao lưu JSON.
          </p>
          <button
            type="button"
            onClick={onGoToLearn}
            className="mt-4 inline-flex items-center gap-2 bg-[#1D4ED8] px-4 py-2 text-sm font-medium text-white hover:bg-blue-800"
          >
            Bắt đầu học khách hàng đầu tiên
          </button>
        </div>
      ) : (
        <div className="space-y-6">
          {/* Profiles Table */}
          <div className="overflow-x-auto border border-[#E2E8F0] bg-white">
            <table className="w-full border-collapse text-left text-sm">
              <thead>
                <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] text-xs font-semibold text-[#475569]">
                  <th className="px-4 py-2.5">MKH</th>
                  <th className="px-4 py-2.5">Tên khách hàng</th>
                  <th className="px-4 py-2.5 text-right">Dòng học</th>
                  <th className="px-4 py-2.5 text-right">Cột AP+</th>
                  <th className="px-4 py-2.5">Sheet tham chiếu</th>
                  <th className="px-4 py-2.5">Cập nhật</th>
                  <th className="px-4 py-2.5 text-right">Thao tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#E2E8F0]">
                {profiles.map((p) => {
                  const isActive = activeProfile?.mkh === p.mkh;
                  return (
                    <tr
                      key={p.mkh}
                      onClick={() => {
                        onSelectMkh(p.mkh);
                        if (testResult && testResult.mkh !== p.mkh) {
                          setTestResult(null);
                        }
                      }}
                      className={`cursor-pointer transition-colors ${
                        isActive ? 'bg-blue-50/70' : 'hover:bg-slate-50/70'
                      }`}
                    >
                      <td className="whitespace-nowrap px-4 py-3 font-mono font-semibold text-[#1D4ED8]">
                        {p.mkh}
                      </td>
                      <td className="px-4 py-3" onClick={(e) => e.stopPropagation()}>
                        {editingMkh === p.mkh ? (
                          <div className="flex items-center gap-2">
                            <input
                              type="text"
                              value={renameValue}
                              onChange={(e) => setRenameValue(e.target.value)}
                              className="border border-[#1D4ED8] bg-white px-2 py-1 text-sm text-[#0F172A] focus:outline-none"
                            />
                            <button
                              type="button"
                              onClick={() => handleSaveRename(p.mkh)}
                              className="bg-[#1D4ED8] px-2.5 py-1 text-xs font-medium text-white"
                            >
                              Lưu
                            </button>
                            <button
                              type="button"
                              onClick={() => setEditingMkh(null)}
                              className="border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs text-[#475569]"
                            >
                              Hủy
                            </button>
                          </div>
                        ) : (
                          <span className="font-medium text-[#0F172A]">{p.customerName}</span>
                        )}
                      </td>
                      <td className="whitespace-nowrap px-4 py-3 text-right tabular-nums-mono text-xs text-[#334155]">
                        {formatViNumber(p.rawRowCountInLearnedFile)}
                      </td>
                      <td className="whitespace-nowrap px-4 py-3 text-right tabular-nums-mono text-xs text-[#334155]">
                        {p.formulaColumns.length}
                      </td>
                      <td className="px-4 py-3 text-xs text-[#475569]">
                        {p.referenceSheetNames.length > 0
                          ? p.referenceSheetNames.join(', ')
                          : 'Không có'}
                      </td>
                      <td className="whitespace-nowrap px-4 py-3 text-xs text-[#64748B] tabular-nums-mono">
                        {formatViDateTime(p.updatedAt)}
                      </td>
                      <td
                        className="whitespace-nowrap px-4 py-3 text-right"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <div className="inline-flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => {
                              onSelectMkh(p.mkh);
                              handleRunSelfTest(p);
                            }}
                            disabled={testingMkh === p.mkh}
                            className="inline-flex items-center gap-1.5 bg-[#1D4ED8] px-3 py-1 text-xs font-medium text-white hover:bg-blue-800 disabled:opacity-50 whitespace-nowrap shrink-0"
                          >
                            <FlaskConical className="h-3.5 w-3.5" />
                            {testingMkh === p.mkh ? 'Đang chạy...' : 'Tự kiểm tra'}
                          </button>
                          <button
                            type="button"
                            onClick={() => handleStartRename(p)}
                            className="p-1.5 text-[#475569] hover:text-[#0F172A]"
                            title="Đổi tên khách hàng"
                          >
                            <Edit3 className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => handleExportProfileJson(p)}
                            className="p-1.5 text-[#475569] hover:text-[#0F172A]"
                            title="Xuất JSON hồ sơ này"
                          >
                            <Download className="h-3.5 w-3.5" />
                          </button>
                          {confirmDeleteMkh === p.mkh ? (
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => handleDeleteProfile(p.mkh)}
                                className="bg-[#DC2626] px-2 py-1 text-xs font-medium text-white"
                              >
                                Xác nhận xóa
                              </button>
                              <button
                                type="button"
                                onClick={() => setConfirmDeleteMkh(null)}
                                className="border border-[#CBD5E1] bg-white px-2 py-1 text-xs text-[#475569]"
                              >
                                Hủy
                              </button>
                            </div>
                          ) : (
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteMkh(p.mkh)}
                              className="p-1.5 text-[#475569] hover:text-[#DC2626]"
                              title="Xóa hồ sơ"
                            >
                              <Trash2 className="h-3.5 w-3.5" />
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          {/* Self-Test Result Panel */}
          {testResult && (
            <div className="border border-[#E2E8F0] bg-white p-5">
              <div className="flex flex-wrap items-center justify-between gap-4 border-b border-[#E2E8F0] pb-4">
                <div>
                  <h2 className="text-base font-bold text-[#0F172A]">
                    Kết quả Tự kiểm tra: {testResult.mkh} - {testResult.customerName}
                  </h2>
                  <p className="mt-1 text-xs text-[#475569]">
                    Chạy lại toàn bộ dữ liệu gốc A:AO qua công thức đã học và so khớp từng ô với kết quả gốc trong file đã học.
                  </p>
                </div>
                <div className="flex items-center gap-6 text-sm tabular-nums-mono">
                  <div>
                    <span className="text-xs text-[#475569]">Tổng ô kiểm: </span>
                    <strong className="text-[#0F172A]">{formatViNumber(testResult.totalChecked)}</strong>
                  </div>
                  <div>
                    <span className="text-xs text-[#475569]">Số ô khớp: </span>
                    <strong className="text-[#16A34A]">{formatViNumber(testResult.matchedCount)}</strong>
                  </div>
                  <div>
                    <span className="text-xs text-[#475569]">Số ô lệch: </span>
                    <strong
                      className={
                        testResult.mismatchedCount > 0 ? 'text-[#DC2626]' : 'text-[#16A34A]'
                      }
                    >
                      {formatViNumber(testResult.mismatchedCount)}
                    </strong>
                  </div>
                </div>
              </div>

              {testResult.unsupportedFunctions.length > 0 && (
                <div className="mt-4 flex items-start gap-2 border border-amber-200 bg-amber-50 p-3 text-xs text-amber-900">
                  <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#D97706]" />
                  <span>
                    Hồ sơ có sử dụng hàm chưa hỗ trợ trên trình duyệt: {testResult.unsupportedFunctions.join(', ')}.
                  </span>
                </div>
              )}

              {testResult.mismatchedCount === 0 ? (
                <div className="mt-4 flex items-center gap-2.5 border border-emerald-200 bg-emerald-50 p-4 text-sm text-emerald-950">
                  <CheckCircle2 className="h-5 w-5 shrink-0 text-[#16A34A]" />
                  <span>
                    Khớp 100% ({formatViNumber(testResult.matchedCount)}/{formatViNumber(testResult.totalChecked)} ô công thức ở DATA BI và BK cho kết quả giống hệt file gốc).
                  </span>
                </div>
              ) : (
                <div className="mt-4 space-y-5">
                  {testResult.diagnosticGroups.length > 0 && (
                    <div className="border border-amber-200 bg-amber-50/50 p-4">
                      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-amber-200 pb-3">
                        <div>
                          <h3 className="text-sm font-bold text-[#0F172A]">
                            Chẩn đoán tự động & Ghi hàng loạt vào Nhật ký sai sót ({testResult.diagnosticGroups.length} nhóm)
                          </h3>
                          <p className="mt-0.5 text-xs text-[#475569]">
                            Hệ thống tự gom nhóm nguyên nhân lệch giữa file gốc và app tính để bạn lưu nhanh vào Nhật ký, tránh lặp lại ở các kỳ sau.
                          </p>
                        </div>
                        <div className="flex flex-wrap items-center gap-2">
                          <button
                            type="button"
                            onClick={() =>
                              setSelectedGroupKeys(
                                new Set(testResult.diagnosticGroups.map((g) => g.groupKey))
                              )
                            }
                            className="border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs font-medium text-[#334155] hover:bg-slate-50"
                          >
                            Chọn tất cả
                          </button>
                          <button
                            type="button"
                            onClick={() => setSelectedGroupKeys(new Set())}
                            className="border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs font-medium text-[#334155] hover:bg-slate-50"
                          >
                            Bỏ chọn
                          </button>
                          <button
                            type="button"
                            onClick={handleSaveBatchDiagnostics}
                            disabled={isSavingBatch || selectedGroupKeys.size === 0}
                            className="inline-flex items-center gap-1.5 bg-[#1D4ED8] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-blue-800 disabled:cursor-not-allowed disabled:opacity-50"
                          >
                            <Flag className="h-3.5 w-3.5" />
                            {isSavingBatch
                              ? 'Đang ghi...'
                              : `Ghi các mục đã chọn vào Nhật ký sai sót (${selectedGroupKeys.size})`}
                          </button>
                        </div>
                      </div>

                      {batchSaveMsg && (
                        <div
                          className={`mt-3 flex items-start gap-2 border p-2.5 text-xs ${
                            batchSaveMsg.type === 'ok'
                              ? 'border-emerald-200 bg-emerald-50 text-emerald-950'
                              : 'border-red-200 bg-red-50 text-red-950'
                          }`}
                        >
                          {batchSaveMsg.type === 'ok' ? (
                            <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#16A34A]" />
                          ) : (
                            <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#DC2626]" />
                          )}
                          <span>{batchSaveMsg.text}</span>
                        </div>
                      )}

                      <div className="mt-3 overflow-x-auto border border-[#E2E8F0] bg-white">
                        <table className="w-full border-collapse text-left text-xs">
                          <thead>
                            <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] font-semibold text-[#475569]">
                              <th className="w-8 px-3 py-2 text-center">Chọn</th>
                              <th className="px-3 py-2">Sheet · Cột / Nhóm</th>
                              <th className="px-3 py-2 text-right">Số ô</th>
                              <th className="px-3 py-2">Mẫu đối chiếu (Gốc / App)</th>
                              <th className="px-3 py-2">Chẩn đoán nguyên nhân & Rule đề xuất</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-[#E2E8F0]">
                            {testResult.diagnosticGroups.map((g) => {
                              const checked = selectedGroupKeys.has(g.groupKey);
                              return (
                                <tr
                                  key={g.groupKey}
                                  onClick={() => handleToggleGroup(g.groupKey)}
                                  className={`cursor-pointer ${
                                    checked ? 'bg-blue-50/40' : 'hover:bg-slate-50/70'
                                  }`}
                                >
                                  <td
                                    className="px-3 py-2 text-center"
                                    onClick={(e) => e.stopPropagation()}
                                  >
                                    <input
                                      type="checkbox"
                                      checked={checked}
                                      onChange={() => handleToggleGroup(g.groupKey)}
                                      className="h-3.5 w-3.5 accent-[#1D4ED8]"
                                    />
                                  </td>
                                  <td className="px-3 py-2">
                                    <div className="font-medium text-[#0F172A]">{g.colLabel}</div>
                                    <div className="text-[#64748B]">{g.sheetName}</div>
                                  </td>
                                  <td className="whitespace-nowrap px-3 py-2 text-right font-mono font-semibold text-[#DC2626] tabular-nums-mono">
                                    {formatViNumber(g.count)}
                                  </td>
                                  <td className="whitespace-nowrap px-3 py-2 font-mono tabular-nums-mono">
                                    <div className="text-[#475569]">Ô {g.sampleAddress}</div>
                                    <div>
                                      <span className="text-[#16A34A]">{g.sampleExpected}</span>
                                      <span className="mx-1 text-[#94A3B8]">/</span>
                                      <span className="text-[#DC2626]">{g.sampleCalculated}</span>
                                    </div>
                                  </td>
                                  <td className="px-3 py-2">
                                    <div className="font-medium text-[#0F172A]">
                                      {g.diagnosedCause}
                                    </div>
                                    <div className="mt-0.5 text-[#475569]">{g.suggestedRule}</div>
                                  </td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}

                  <div>
                    <div className="mb-2 text-xs font-semibold text-[#DC2626]">
                      Chi tiết các ô có kết quả lệch ({testResult.mismatches.length} ô):
                    </div>
                    <div className="max-h-96 overflow-auto border border-[#E2E8F0]">
                      <table className="w-full border-collapse text-left text-xs">
                        <thead>
                          <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] font-semibold text-[#475569]">
                            <th className="px-3 py-2">Sheet</th>
                            <th className="px-3 py-2">Ô</th>
                            <th className="px-3 py-2">Công thức</th>
                            <th className="px-3 py-2 text-right">Kết quả file gốc</th>
                            <th className="px-3 py-2 text-right">App tính</th>
                            <th className="px-3 py-2">Chẩn đoán nguyên nhân</th>
                            <th className="px-3 py-2 text-right">Ghi sai sót</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-[#E2E8F0]">
                          {testResult.mismatches.map((m, idx) => (
                            <tr key={idx} className="hover:bg-red-50/40">
                              <td className="whitespace-nowrap px-3 py-2 text-[#475569]">
                                {m.sheetName}
                              </td>
                              <td className="whitespace-nowrap px-3 py-2 font-mono font-semibold text-[#0F172A]">
                                {m.address}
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
                              <td className="whitespace-nowrap px-3 py-2 text-right">
                                <button
                                  type="button"
                                  onClick={() =>
                                    onLogDiscrepancy({
                                      mkh: testResult.mkh,
                                      customerName: testResult.customerName,
                                      sheetName: m.sheetName,
                                      cellOrColumn: m.address,
                                      calculatedValue: String(m.calculatedValue ?? ''),
                                      expectedValue: String(m.expectedValue ?? ''),
                                      reasonOrRule: `${m.diagnosedCause} (${m.suggestedRule}) — Công thức: ${m.formula}`,
                                      source: 'self_test',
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
                </div>
              )}
            </div>
          )}

          {/* Active Profile Detail */}
          {activeProfile && (
            <div className="border border-[#E2E8F0] bg-white p-5">
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-[#E2E8F0] pb-3">
                <div>
                  <h2 className="text-base font-semibold text-[#0F172A]">
                    Chi tiết hồ sơ: {activeProfile.mkh} - {activeProfile.customerName}
                  </h2>
                  <p className="text-xs text-[#475569]">
                    File mẫu: {activeProfile.sourceFileName} · DATA BI "{activeProfile.dataBiSheetName}" (tiêu đề dòng {activeProfile.dataBiHeaderRow}) · BK "{activeProfile.bkSheetName}"
                    {activeProfile.calcConfig
                      ? ` · Cấu hình tính: ${describeCalcConfigVi(activeProfile.calcConfig)}`
                      : ''}
                  </p>
                </div>
              </div>

              <div className="mt-4 overflow-x-auto border border-[#E2E8F0]">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] font-semibold text-[#475569]">
                      <th className="px-3 py-2">Cột</th>
                      <th className="px-3 py-2">Tên cột phí / công thức</th>
                      <th className="px-3 py-2">Công thức chuẩn dòng đầu</th>
                      <th className="px-3 py-2">Sheet tham chiếu</th>
                      <th className="px-3 py-2">Giải thích</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#E2E8F0]">
                    {activeProfile.formulaColumns.map((fc) => (
                      <tr key={fc.colIndex}>
                        <td className="whitespace-nowrap px-3 py-2 font-mono font-semibold text-[#1D4ED8]">
                          {fc.colLetter}
                        </td>
                        <td className="px-3 py-2 font-medium text-[#0F172A]">{fc.headerName}</td>
                        <td className="max-w-xs break-all px-3 py-2 font-mono text-[#334155]">
                          {fc.firstRowFormula}
                        </td>
                        <td className="px-3 py-2 text-[#475569]">
                          {fc.referencedSheets.length > 0 ? fc.referencedSheets.join(', ') : 'Nội bộ'}
                        </td>
                        <td className="max-w-sm px-3 py-2 text-[#334155]">
                          {fc.vietnameseExplanation}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
}
