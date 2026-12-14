import { useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCheck,
  CheckCircle2,
  Download,
  Edit3,
  FlaskConical,
  Trash2,
  Upload,
  Flag,
} from 'lucide-react';
import type {
  ConfirmedDiscrepancyRule,
  CustomerProfile,
  ErrorLogEntry,
  SelfTestResult,
} from '../types/domain';
import {
  deleteConfirmedRuleCloud,
  deleteProfileCloud as deleteProfile,
  importFullBackupCloud as importFullBackup,
  renameProfileCloud as renameProfile,
  saveConfirmedRulesBatchCloud,
  saveErrorLogsBatchCloud as saveErrorLogsBatch,
  updateProfileCalibrationCloud,
} from '../storage/cloudStorage';
import { runProfileSelfTest } from '../engine/excelExport';
import { DEFAULT_CALC_CONFIG, describeCalcConfigVi } from '../engine/formulaEngine';
import {
  buildConfirmedRuleFromDiagnosticGroup,
  doesMismatchMatchConfirmedRule,
  isCalibrationMismatchWarning,
} from '../engine/confirmedRules';
import { useAuth } from '../contexts/AuthContext';
import { formatViNumber, isDashOrEmptyValue } from '../engine/formulaUtils';
import { downloadJsonFile, formatViDateTime } from '../utils/download';

interface ProfilesSelfTestViewProps {
  profiles: CustomerProfile[];
  confirmedRules?: ConfirmedDiscrepancyRule[];
  selectedMkh: string | null;
  onSelectMkh: (mkh: string | null) => void;
  onRefresh: () => Promise<void>;
  onGoToLearn: () => void;
  onLogDiscrepancy: (prefill: Partial<ErrorLogEntry>) => void;
}

export function ProfilesSelfTestView({
  profiles,
  confirmedRules = [],
  selectedMkh,
  onSelectMkh,
  onRefresh,
  onGoToLearn,
  onLogDiscrepancy,
}: ProfilesSelfTestViewProps) {
  const { user } = useAuth();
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
  const [isConfirmingBatch, setIsConfirmingBatch] = useState(false);
  const [deletingRuleId, setDeletingRuleId] = useState<string | null>(null);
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
      const res = await runProfileSelfTest(p, confirmedRules);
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

  async function handleConfirmBatchCorrect() {
    if (!testResult || !activeProfile) return;
    const selectedGroups = testResult.diagnosticGroups.filter((g) =>
      selectedGroupKeys.has(g.groupKey)
    );
    if (selectedGroups.length === 0) {
      setBatchSaveMsg({
        type: 'err',
        text: 'Vui lòng chọn ít nhất 1 nhóm chênh lệch để xác nhận đúng.',
      });
      return;
    }

    setIsConfirmingBatch(true);
    setBatchSaveMsg(null);
    try {
      const rulesToSave = selectedGroups.map((g) =>
        buildConfirmedRuleFromDiagnosticGroup(
          g,
          { mkh: activeProfile.mkh, customerName: activeProfile.customerName },
          user?.email ?? undefined
        )
      );

      await saveConfirmedRulesBatchCloud(rulesToSave);

      const remainingMismatches = testResult.mismatches.filter(
        (m) => !doesMismatchMatchConfirmedRule(m, rulesToSave)
      );
      const newlyConfirmedCells = testResult.mismatches.length - remainingMismatches.length;
      const newMatchedCount = testResult.matchedCount + newlyConfirmedCells;
      const newMismatchedCount = remainingMismatches.length;
      const newConfirmedMatchCount = (testResult.confirmedMatchCount ?? 0) + newlyConfirmedCells;
      const remainingGroups = testResult.diagnosticGroups.filter(
        (g) => !selectedGroupKeys.has(g.groupKey)
      );

      const updatedWarnings =
        newMismatchedCount === 0
          ? activeProfile.warnings.filter((w) => !isCalibrationMismatchWarning(w))
          : activeProfile.warnings;

      await updateProfileCalibrationCloud(activeProfile.mkh, {
        learningCalibration: {
          totalChecked: testResult.totalChecked,
          matchedCount: newMatchedCount,
          mismatchedCount: newMismatchedCount,
          usedAutoCalibration: activeProfile.learningCalibration?.usedAutoCalibration ?? false,
          appliedConfigLabel: describeCalcConfigVi(
            activeProfile.calcConfig ?? DEFAULT_CALC_CONFIG
          ),
          sampleMismatches: remainingMismatches.slice(0, 25),
        },
        warnings: updatedWarnings,
      });

      setTestResult({
        ...testResult,
        matchedCount: newMatchedCount,
        mismatchedCount: newMismatchedCount,
        confirmedMatchCount: newConfirmedMatchCount,
        mismatches: remainingMismatches,
        diagnosticGroups: remainingGroups,
      });
      setSelectedGroupKeys(new Set(remainingGroups.map((g) => g.groupKey)));

      const matchPct =
        testResult.totalChecked > 0
          ? Math.round((newMatchedCount / testResult.totalChecked) * 1000) / 10
          : 100;

      setStatusMsg({
        type: 'ok',
        text: `Đã xác nhận đúng ${selectedGroups.length} nhóm (${formatViNumber(newlyConfirmedCells)} ô) làm quy tắc chung cho mọi khách hàng. Độ tương thích hồ sơ ${activeProfile.mkh} hiện đạt ${matchPct}%.`,
      });
      setBatchSaveMsg({
        type: 'ok',
        text: `Đã lưu quy tắc xác nhận đúng và gỡ cảnh báo lệch cho ${formatViNumber(newlyConfirmedCells)} ô.`,
      });

      await onRefresh();
    } catch (err) {
      setBatchSaveMsg({
        type: 'err',
        text:
          err instanceof Error
            ? err.message
            : 'Không thể lưu xác nhận đúng cho các mục đã chọn.',
      });
    } finally {
      setIsConfirmingBatch(false);
    }
  }

  async function handleDeleteConfirmedRule(ruleId: string) {
    setDeletingRuleId(ruleId);
    try {
      await deleteConfirmedRuleCloud(ruleId);
      await onRefresh();
      setStatusMsg({
        type: 'ok',
        text: 'Đã gỡ quy tắc xác nhận chung. Bạn có thể chạy lại Tự kiểm tra để đối soát theo mặc định.',
      });
    } catch (err) {
      setStatusMsg({
        type: 'err',
        text: err instanceof Error ? err.message : 'Không thể gỡ quy tắc xác nhận.',
      });
    } finally {
      setDeletingRuleId(null);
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
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <h1 className="font-display text-2xl sm:text-[26px] font-bold tracking-tight text-[#004A70]">
            Hồ sơ khách hàng & Tự kiểm tra
          </h1>
          <p className="mt-1 text-sm text-[#64748B]">
            Quản lý hồ sơ đã học theo Mã khách hàng (MKH) và chạy kiểm thử công thức trên chính file gốc để bảo đảm độ khớp 100%.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2.5">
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
            className="inline-flex min-h-[40px] items-center gap-2 rounded-xl border border-[#004A70]/30 bg-white px-4 py-2 text-sm font-medium text-[#004A70] hover:bg-[#EDF4F8] transition-colors whitespace-nowrap shrink-0"
          >
            <Upload className="h-4 w-4 text-[#004A70]" />
            Nhập hồ sơ JSON
          </button>
          <button
            type="button"
            onClick={onGoToLearn}
            className="inline-flex min-h-[40px] items-center gap-2 rounded-xl bg-[#F26522] px-4 py-2 text-sm font-semibold text-white hover:bg-[#DA5516] transition-colors whitespace-nowrap shrink-0"
          >
            Học khách hàng mới
          </button>
        </div>
      </div>

      {statusMsg && (
        <div
          className={`flex items-start gap-2.5 rounded-2xl border p-4 text-sm ${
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
        <div className="ghn-card p-10 text-center">
          <h2 className="font-display text-base font-semibold text-[#0F172A]">
            Chưa có hồ sơ khách hàng nào
          </h2>
          <p className="mt-1 text-sm text-[#64748B]">
            Hãy tải lên file Excel mẫu của một khách hàng ở mục Học khách hàng hoặc nhập tệp sao lưu JSON.
          </p>
          <button
            type="button"
            onClick={onGoToLearn}
            className="mt-5 inline-flex min-h-[42px] items-center gap-2 rounded-xl bg-[#004A70] px-5 py-2.5 text-sm font-medium text-white hover:bg-[#003856] transition-colors"
          >
            Bắt đầu học khách hàng đầu tiên
          </button>
        </div>
      ) : (
        <div className="space-y-6">
          {/* Profiles Table */}
          <div className="ghn-card overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-left text-sm">
                <thead>
                  <tr className="border-b border-[#E5ECF2] bg-[#F7F9FB] text-xs font-semibold text-[#64748B]">
                    <th className="px-4 py-3">MKH</th>
                    <th className="px-4 py-3">Tên khách hàng</th>
                    <th className="px-4 py-3 text-right">Dòng học</th>
                    <th className="px-4 py-3 text-right">Cột AP+</th>
                    <th className="px-4 py-3">Sheet tham chiếu</th>
                    <th className="px-4 py-3">Cập nhật</th>
                    <th className="px-4 py-3 text-right">Thao tác</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#F1F5F9]">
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
                          isActive ? 'bg-[#EDF4F8]/70' : 'hover:bg-[#F7F9FB]'
                        }`}
                      >
                        <td className="whitespace-nowrap px-4 py-3 font-mono font-semibold text-[#004A70]">
                          {p.mkh}
                        </td>
                        <td className="px-4 py-3" onClick={(e) => e.stopPropagation()}>
                          {editingMkh === p.mkh ? (
                            <div className="flex items-center gap-2">
                              <input
                                type="text"
                                value={renameValue}
                                onChange={(e) => setRenameValue(e.target.value)}
                                className="ghn-input px-2.5 py-1 text-sm"
                              />
                              <button
                                type="button"
                                onClick={() => handleSaveRename(p.mkh)}
                                className="rounded-lg bg-[#004A70] px-2.5 py-1 text-xs font-medium text-white"
                              >
                                Lưu
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingMkh(null)}
                                className="rounded-lg border border-[#D2DDE6] bg-white px-2.5 py-1 text-xs text-[#475569]"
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
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => {
                                onSelectMkh(p.mkh);
                                handleRunSelfTest(p);
                              }}
                              disabled={testingMkh === p.mkh}
                              className="inline-flex min-h-[34px] items-center gap-1.5 rounded-xl bg-[#004A70] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#003856] disabled:opacity-50 whitespace-nowrap shrink-0 transition-colors"
                            >
                              <FlaskConical className="h-3.5 w-3.5" />
                              {testingMkh === p.mkh ? 'Đang chạy...' : 'Tự kiểm tra'}
                            </button>
                            <button
                              type="button"
                              onClick={() => handleStartRename(p)}
                              className="rounded-lg p-1.5 text-[#475569] hover:bg-[#F1F5F9] hover:text-[#0F172A] transition-colors"
                              title="Đổi tên khách hàng"
                            >
                              <Edit3 className="h-3.5 w-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => handleExportProfileJson(p)}
                              className="rounded-lg p-1.5 text-[#475569] hover:bg-[#F1F5F9] hover:text-[#0F172A] transition-colors"
                              title="Xuất JSON hồ sơ này"
                            >
                              <Download className="h-3.5 w-3.5" />
                            </button>
                            {confirmDeleteMkh === p.mkh ? (
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => handleDeleteProfile(p.mkh)}
                                  className="rounded-lg bg-[#DC2626] px-2.5 py-1 text-xs font-medium text-white"
                                >
                                  Xác nhận xóa
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setConfirmDeleteMkh(null)}
                                  className="rounded-lg border border-[#D2DDE6] bg-white px-2.5 py-1 text-xs text-[#475569]"
                                >
                                  Hủy
                                </button>
                              </div>
                            ) : (
                              <button
                                type="button"
                                onClick={() => setConfirmDeleteMkh(p.mkh)}
                                className="rounded-lg p-1.5 text-[#475569] hover:bg-red-50 hover:text-[#DC2626] transition-colors"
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
          </div>

          {/* Self-Test Result Panel */}
          {testResult && (
            <div className="ghn-card p-5 sm:p-6">
              <div className="flex flex-wrap items-center justify-between gap-4 border-b border-[#E5ECF2] pb-4">
                <div>
                  <h2 className="font-display text-base font-bold text-[#0F172A]">
                    Kết quả Tự kiểm tra: {testResult.mkh} - {testResult.customerName}
                  </h2>
                  <p className="mt-1 text-xs text-[#64748B]">
                    Chạy lại toàn bộ dữ liệu gốc A:AO qua công thức đã học và so khớp từng ô với kết quả gốc trong file đã học.
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-5 text-sm tabular-nums-mono">
                  <div>
                    <span className="text-xs text-[#64748B]">Tổng ô kiểm: </span>
                    <strong className="text-[#0F172A]">{formatViNumber(testResult.totalChecked)}</strong>
                  </div>
                  <div>
                    <span className="text-xs text-[#64748B]">Số ô khớp: </span>
                    <strong className="text-[#16A34A]">{formatViNumber(testResult.matchedCount)}</strong>
                  </div>
                  <div>
                    <span className="text-xs text-[#64748B]">Số ô lệch: </span>
                    <strong
                      className={
                        testResult.mismatchedCount > 0 ? 'text-[#F26522]' : 'text-[#16A34A]'
                      }
                    >
                      {formatViNumber(testResult.mismatchedCount)}
                    </strong>
                  </div>
                </div>
              </div>

              {testResult.unsupportedFunctions.length > 0 && (
                <div className="mt-4 flex items-start gap-2.5 rounded-xl border border-[#FED7AA] bg-[#FFF4ED] p-3.5 text-xs text-[#9A3412]">
                  <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#F26522]" />
                  <span>
                    Hồ sơ có sử dụng hàm chưa hỗ trợ trên trình duyệt: {testResult.unsupportedFunctions.join(', ')}.
                  </span>
                </div>
              )}

              {testResult.mismatchedCount === 0 ? (
                <div className="mt-4 flex items-center gap-2.5 rounded-xl border border-emerald-200 bg-emerald-50 p-4 text-sm text-emerald-950">
                  <CheckCircle2 className="h-5 w-5 shrink-0 text-[#16A34A]" />
                  <span>
                    Khớp 100% ({formatViNumber(testResult.matchedCount)}/{formatViNumber(testResult.totalChecked)} ô công thức ở DATA BI và BK đạt chuẩn
                    {(testResult.confirmedMatchCount ?? 0) > 0
                      ? `, gồm ${formatViNumber(testResult.confirmedMatchCount ?? 0)} ô đã xác nhận đúng theo quy tắc chung`
                      : ' giống hệt file gốc'}
                    ).
                  </span>
                </div>
              ) : (
                <div className="mt-4 space-y-5">
                  {testResult.diagnosticGroups.length > 0 && (
                    <div className="rounded-xl border border-[#FED7AA] bg-[#FFF4ED]/70 p-4">
                      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-[#FED7AA] pb-3">
                        <div>
                          <h3 className="text-sm font-bold text-[#0F172A]">
                            Chẩn đoán tự động & Xử lý chênh lệch ({testResult.diagnosticGroups.length} nhóm)
                          </h3>
                          <p className="mt-0.5 text-xs text-[#64748B]">
                            Tick chọn các nhóm bên dưới để xác nhận kết quả tính là đúng (áp dụng chung cho mọi khách hàng & tăng độ tương thích) hoặc ghi vào Nhật ký sai sót.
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
                            className="rounded-xl border border-[#D2DDE6] bg-white px-3 py-1.5 text-xs font-medium text-[#334155] hover:bg-[#F7F9FB]"
                          >
                            Chọn tất cả
                          </button>
                          <button
                            type="button"
                            onClick={() => setSelectedGroupKeys(new Set())}
                            className="rounded-xl border border-[#D2DDE6] bg-white px-3 py-1.5 text-xs font-medium text-[#334155] hover:bg-[#F7F9FB]"
                          >
                            Bỏ chọn
                          </button>
                          <button
                            type="button"
                            onClick={handleConfirmBatchCorrect}
                            disabled={
                              isConfirmingBatch ||
                              isSavingBatch ||
                              selectedGroupKeys.size === 0
                            }
                            className="inline-flex items-center gap-1.5 rounded-xl bg-[#16A34A] px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] disabled:cursor-not-allowed disabled:opacity-50 transition-colors"
                          >
                            <CheckCheck className="h-3.5 w-3.5" />
                            {isConfirmingBatch
                              ? 'Đang xác nhận...'
                              : `Xác nhận đúng (${selectedGroupKeys.size})`}
                          </button>
                          <button
                            type="button"
                            onClick={handleSaveBatchDiagnostics}
                            disabled={
                              isSavingBatch ||
                              isConfirmingBatch ||
                              selectedGroupKeys.size === 0
                            }
                            className="inline-flex items-center gap-1.5 rounded-xl bg-[#004A70] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#003856] disabled:cursor-not-allowed disabled:opacity-50 transition-colors"
                          >
                            <Flag className="h-3.5 w-3.5" />
                            {isSavingBatch
                              ? 'Đang ghi...'
                              : `Ghi Nhật ký (${selectedGroupKeys.size})`}
                          </button>
                        </div>
                      </div>

                      {batchSaveMsg && (
                        <div
                          className={`mt-3 flex items-start gap-2 rounded-xl border p-2.5 text-xs ${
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

                      <div className="mt-3 overflow-x-auto rounded-xl border border-[#E5ECF2] bg-white">
                        <table className="w-full border-collapse text-left text-xs">
                          <thead>
                            <tr className="border-b border-[#E5ECF2] bg-[#F7F9FB] font-semibold text-[#64748B]">
                              <th className="w-8 px-3 py-2 text-center">Chọn</th>
                              <th className="px-3 py-2">Sheet · Cột / Nhóm</th>
                              <th className="px-3 py-2 text-right">Số ô</th>
                              <th className="px-3 py-2">Mẫu đối chiếu (Gốc / App)</th>
                              <th className="px-3 py-2">Chẩn đoán nguyên nhân & Rule đề xuất</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-[#F1F5F9]">
                            {testResult.diagnosticGroups.map((g) => {
                              const checked = selectedGroupKeys.has(g.groupKey);
                              return (
                                <tr
                                  key={g.groupKey}
                                  onClick={() => handleToggleGroup(g.groupKey)}
                                  className={`cursor-pointer ${
                                    checked ? 'bg-[#EDF4F8]/60' : 'hover:bg-[#F7F9FB]'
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
                                      className="h-3.5 w-3.5 accent-[#004A70]"
                                    />
                                  </td>
                                  <td className="px-3 py-2">
                                    <div className="font-medium text-[#0F172A]">{g.colLabel}</div>
                                    <div className="text-[#64748B]">{g.sheetName}</div>
                                  </td>
                                  <td className="whitespace-nowrap px-3 py-2 text-right font-mono font-semibold text-[#F26522] tabular-nums-mono">
                                    {formatViNumber(g.count)}
                                  </td>
                                  <td className="whitespace-nowrap px-3 py-2 font-mono tabular-nums-mono">
                                    <div className="text-[#475569]">Ô {g.sampleAddress}</div>
                                    <div>
                                      <span className="text-[#16A34A]">{g.sampleExpected}</span>
                                      <span className="mx-1 text-[#94A3B8]">/</span>
                                      <span className="text-[#F26522]">{g.sampleCalculated}</span>
                                    </div>
                                  </td>
                                  <td className="px-3 py-2">
                                    <div className="font-medium text-[#0F172A]">
                                      {g.diagnosedCause}
                                    </div>
                                    <div className="mt-0.5 text-[#64748B]">{g.suggestedRule}</div>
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
                    <div className="mb-2 text-xs font-semibold text-[#F26522]">
                      Chi tiết các ô có kết quả lệch ({testResult.mismatches.length} ô):
                    </div>
                    <div className="max-h-96 overflow-auto rounded-xl border border-[#E5ECF2]">
                      <table className="w-full border-collapse text-left text-xs">
                        <thead>
                          <tr className="border-b border-[#E5ECF2] bg-[#F7F9FB] font-semibold text-[#64748B]">
                            <th className="px-3 py-2.5">Sheet</th>
                            <th className="px-3 py-2.5">Ô</th>
                            <th className="px-3 py-2.5">Công thức</th>
                            <th className="px-3 py-2.5 text-right">Kết quả file gốc</th>
                            <th className="px-3 py-2.5 text-right">App tính</th>
                            <th className="px-3 py-2.5">Chẩn đoán nguyên nhân</th>
                            <th className="px-3 py-2.5 text-right">Ghi sai sót</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-[#F1F5F9]">
                          {testResult.mismatches.map((m, idx) => (
                            <tr key={idx} className="hover:bg-[#FFF4ED]/50">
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
                              <td className="whitespace-nowrap px-3 py-2 text-right font-mono text-[#F26522] tabular-nums-mono">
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
                                  className="inline-flex items-center gap-1 font-medium text-[#004A70] hover:underline"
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
            <div className="ghn-card p-5 sm:p-6">
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-[#E5ECF2] pb-3.5">
                <div>
                  <h2 className="font-display text-base font-semibold text-[#0F172A]">
                    Chi tiết hồ sơ: {activeProfile.mkh} - {activeProfile.customerName}
                  </h2>
                  <p className="mt-0.5 text-xs text-[#64748B]">
                    File mẫu: {activeProfile.sourceFileName} · DATA BI "{activeProfile.dataBiSheetName}" (tiêu đề dòng {activeProfile.dataBiHeaderRow}) · BK "{activeProfile.bkSheetName}"
                    {activeProfile.calcConfig
                      ? ` · Cấu hình tính: ${describeCalcConfigVi(activeProfile.calcConfig)}`
                      : ''}
                  </p>
                </div>
              </div>

              <div className="mt-4 overflow-x-auto rounded-xl border border-[#E5ECF2]">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-[#E5ECF2] bg-[#F7F9FB] font-semibold text-[#64748B]">
                      <th className="px-3 py-2.5">Cột</th>
                      <th className="px-3 py-2.5">Tên cột phí / công thức</th>
                      <th className="px-3 py-2.5">Công thức chuẩn dòng đầu</th>
                      <th className="px-3 py-2.5">Sheet tham chiếu</th>
                      <th className="px-3 py-2.5">Giải thích</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#F1F5F9]">
                    {activeProfile.formulaColumns.map((fc) => (
                      <tr key={fc.colIndex} className="hover:bg-[#F7F9FB]">
                        <td className="whitespace-nowrap px-3 py-2.5 font-mono font-semibold text-[#004A70]">
                          {fc.colLetter}
                        </td>
                        <td className="px-3 py-2.5 font-medium text-[#0F172A]">{fc.headerName}</td>
                        <td className="max-w-xs break-all px-3 py-2.5 font-mono text-[#334155]">
                          {fc.firstRowFormula}
                        </td>
                        <td className="px-3 py-2.5 text-[#475569]">
                          {fc.referencedSheets.length > 0 ? fc.referencedSheets.join(', ') : 'Nội bộ'}
                        </td>
                        <td className="max-w-sm px-3 py-2.5 text-[#334155]">
                          {fc.vietnameseExplanation}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* Active Global Confirmed Rules */}
          {confirmedRules.length > 0 && (
            <div className="ghn-card p-5 sm:p-6">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E5ECF2] pb-3.5">
                <div>
                  <h2 className="font-display text-base font-semibold text-[#004A70]">
                    Quy tắc xác nhận đúng áp dụng chung ({confirmedRules.length})
                  </h2>
                  <p className="mt-0.5 text-xs text-[#64748B]">
                    Các nhóm đối chiếu này đã được xác nhận kết quả là đúng và tự động bỏ qua cảnh báo lệch cho toàn bộ khách hàng.
                  </p>
                </div>
              </div>

              <div className="mt-4 overflow-x-auto rounded-xl border border-[#E5ECF2]">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-[#E5ECF2] bg-[#F7F9FB] font-semibold text-[#64748B]">
                      <th className="px-3 py-2.5">Sheet · Cột</th>
                      <th className="px-3 py-2.5">Nguyên nhân chênh lệch đã xác nhận</th>
                      <th className="px-3 py-2.5">Mẫu khởi tạo</th>
                      <th className="px-3 py-2.5">Ngày xác nhận</th>
                      <th className="px-3 py-2.5 text-right">Thao tác</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#F1F5F9]">
                    {confirmedRules.map((rule) => (
                      <tr key={rule.id} className="hover:bg-[#F7F9FB]">
                        <td className="px-3 py-2.5">
                          <div className="font-medium text-[#004A70]">{rule.colLabel}</div>
                          <div className="text-[#64748B]">{rule.sheetName}</div>
                        </td>
                        <td className="px-3 py-2.5 text-[#0F172A]">
                          <div className="font-medium">{rule.diagnosedCause}</div>
                          <div className="mt-0.5 text-[#64748B]">{rule.suggestedRule}</div>
                        </td>
                        <td className="whitespace-nowrap px-3 py-2.5 font-mono text-[#475569]">
                          {rule.sourceMkh}
                        </td>
                        <td className="whitespace-nowrap px-3 py-2.5 text-[#64748B] tabular-nums-mono">
                          {formatViDateTime(rule.confirmedAt)}
                        </td>
                        <td className="whitespace-nowrap px-3 py-2.5 text-right">
                          <button
                            type="button"
                            disabled={deletingRuleId === rule.id}
                            onClick={() => void handleDeleteConfirmedRule(rule.id)}
                            className="inline-flex items-center gap-1 rounded-lg px-2.5 py-1 text-xs font-medium text-[#DC2626] hover:bg-red-50 disabled:opacity-50"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                            {deletingRuleId === rule.id ? 'Đang gỡ...' : 'Gỡ quy tắc'}
                          </button>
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
