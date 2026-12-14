import { useCallback, useEffect, useState } from 'react';
import type { CustomerProfile, ErrorLogEntry } from './types/domain';
import {
  ensureDefaultGlobalRules,
  getAllErrorLogs,
  getAllProfiles,
} from './storage/indexedDb';
import { LearnCustomerView } from './components/LearnCustomerView';
import { ExportStatementView } from './components/ExportStatementView';
import { ProfilesSelfTestView } from './components/ProfilesSelfTestView';
import { ErrorLogView } from './components/ErrorLogView';
import { BackupModal } from './components/BackupModal';

type WorkspaceTab = 'export' | 'learn' | 'profiles' | 'logs';

export default function App() {
  const [activeTab, setActiveTab] = useState<WorkspaceTab>('learn');
  const [profiles, setProfiles] = useState<CustomerProfile[]>([]);
  const [errorLogs, setErrorLogs] = useState<ErrorLogEntry[]>([]);
  const [selectedProfileMkh, setSelectedProfileMkh] = useState<string | null>(null);
  const [logPrefill, setLogPrefill] = useState<Partial<ErrorLogEntry> | null>(null);
  const [isBackupOpen, setIsBackupOpen] = useState(false);
  const [dbError, setDbError] = useState<string | null>(null);
  const [initialLoaded, setInitialLoaded] = useState(false);

  const loadAllData = useCallback(async () => {
    try {
      await ensureDefaultGlobalRules();
      const [loadedProfiles, loadedLogs] = await Promise.all([
        getAllProfiles(),
        getAllErrorLogs(),
      ]);
      setProfiles(loadedProfiles);
      setErrorLogs(loadedLogs);
      setDbError(null);
      if (!initialLoaded && loadedProfiles.length > 0) {
        setActiveTab('export');
        setSelectedProfileMkh(loadedProfiles[0].mkh);
      }
      setInitialLoaded(true);
    } catch (err) {
      setDbError(
        err instanceof Error ? err.message : 'Không thể truy cập IndexedDB trong trình duyệt.'
      );
      setInitialLoaded(true);
    }
  }, [initialLoaded]);

  useEffect(() => {
    loadAllData();
  }, [loadAllData]);

  function handleLogDiscrepancy(prefill: Partial<ErrorLogEntry>) {
    setLogPrefill(prefill);
    setActiveTab('logs');
  }

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-[#0F172A] flex flex-col">
      {/* Top Bar: 3 zones separated by gap-8 */}
      <header className="sticky top-0 z-30 border-b border-[#E2E8F0] bg-white">
        <div className="mx-auto flex max-w-[1440px] items-center justify-between gap-8 px-6 py-3.5">
          {/* Zone 1: Brand title wordmark */}
          <button
            type="button"
            onClick={() => setActiveTab(profiles.length > 0 ? 'export' : 'learn')}
            className="font-display text-lg font-bold tracking-tight text-[#0F172A] whitespace-nowrap shrink-0 text-left"
          >
            Đối soát bảng kê
          </button>

          {/* Zone 2: 4 single-line navigation links */}
          <nav
            className="flex items-center gap-6 overflow-x-auto text-sm font-medium"
            aria-label="Điều hướng chính"
          >
            <button
              type="button"
              onClick={() => setActiveTab('learn')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'learn'
                  ? 'border-[#1D4ED8] text-[#1D4ED8]'
                  : 'border-transparent text-[#475569] hover:text-[#0F172A]'
              }`}
            >
              Học khách hàng
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('export')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'export'
                  ? 'border-[#1D4ED8] text-[#1D4ED8]'
                  : 'border-transparent text-[#475569] hover:text-[#0F172A]'
              }`}
            >
              Xuất bảng kê
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('profiles')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'profiles'
                  ? 'border-[#1D4ED8] text-[#1D4ED8]'
                  : 'border-transparent text-[#475569] hover:text-[#0F172A]'
              }`}
            >
              Tự kiểm tra
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('logs')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'logs'
                  ? 'border-[#1D4ED8] text-[#1D4ED8]'
                  : 'border-transparent text-[#475569] hover:text-[#0F172A]'
              }`}
            >
              Nhật ký sai sót
            </button>
          </nav>

          {/* Zone 3: 1 primary action */}
          <div className="shrink-0">
            <button
              type="button"
              onClick={() => setIsBackupOpen(true)}
              className="bg-[#1D4ED8] px-4 py-2 text-xs font-medium text-white hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
            >
              Sao lưu JSON
            </button>
          </div>
        </div>
      </header>

      {/* Main Workspace Container */}
      <div className="mx-auto flex w-full max-w-[1440px] flex-1 flex-col lg:flex-row">
        {/* Left Sidebar: Saved Customer Profiles Reference */}
        <aside className="w-full shrink-0 border-b border-[#E2E8F0] bg-white p-5 lg:w-[270px] lg:border-b-0 lg:border-r">
          <div className="flex items-center justify-between border-b border-[#E2E8F0] pb-3">
            <h2 className="text-xs font-semibold text-[#475569]">
              Hồ sơ đã học ({profiles.length})
            </h2>
            <button
              type="button"
              onClick={() => setActiveTab('learn')}
              className="text-xs font-medium text-[#1D4ED8] hover:underline whitespace-nowrap shrink-0"
            >
              + Thêm mới
            </button>
          </div>

          {profiles.length === 0 ? (
            <p className="mt-3 text-xs leading-relaxed text-[#64748B]">
              Chưa có khách hàng nào được lưu. Tải file Excel tháng trước ở mục Học khách hàng để bắt đầu.
            </p>
          ) : (
            <ul className="mt-3 space-y-1">
              {profiles.map((p) => {
                const isSelected = selectedProfileMkh === p.mkh && activeTab === 'profiles';
                return (
                  <li key={p.mkh}>
                    <button
                      type="button"
                      onClick={() => {
                        setSelectedProfileMkh(p.mkh);
                        setActiveTab('profiles');
                      }}
                      className={`w-full border px-3 py-2 text-left transition-colors ${
                        isSelected
                          ? 'border-[#1D4ED8] bg-blue-50/70'
                          : 'border-transparent hover:border-[#E2E8F0] hover:bg-[#F8FAFC]'
                      }`}
                    >
                      <div className="truncate text-sm font-medium text-[#0F172A]">
                        {p.customerName}
                      </div>
                      <div className="mt-0.5 flex items-center gap-1.5 text-xs text-[#64748B] tabular-nums-mono">
                        <span className="font-mono text-[#1D4ED8]">{p.mkh}</span>
                        <span>·</span>
                        <span>{p.formulaColumns.length} cột phí</span>
                      </div>
                    </button>
                  </li>
                );
              })}
            </ul>
          )}

          <div className="mt-6 border-t border-[#E2E8F0] pt-4 text-xs text-[#64748B] space-y-1">
            <div>
              Nhật ký sai sót: <span className="tabular-nums-mono font-medium text-[#0F172A]">{errorLogs.length}</span> mục
            </div>
            <div>Xử lý hoàn toàn trên trình duyệt</div>
          </div>
        </aside>

        {/* Main Viewport */}
        <main className="min-w-0 flex-1 p-6 lg:p-8">
          {dbError && (
            <div className="mb-6 border border-red-200 bg-red-50 p-4 text-sm text-red-900">
              Lỗi lưu trữ cục bộ: {dbError}
            </div>
          )}

          {activeTab === 'learn' && (
            <LearnCustomerView
              existingProfiles={profiles}
              onProfileSaved={async (saved) => {
                setSelectedProfileMkh(saved.mkh);
                await loadAllData();
              }}
              onGoToProfiles={() => setActiveTab('profiles')}
            />
          )}

          {activeTab === 'export' && (
            <ExportStatementView
              profiles={profiles}
              errorLogs={errorLogs}
              onGoToLearn={() => setActiveTab('learn')}
              onLogDiscrepancy={handleLogDiscrepancy}
              onErrorLogsSaved={loadAllData}
            />
          )}

          {activeTab === 'profiles' && (
            <ProfilesSelfTestView
              profiles={profiles}
              selectedMkh={selectedProfileMkh}
              onSelectMkh={setSelectedProfileMkh}
              onRefresh={loadAllData}
              onGoToLearn={() => setActiveTab('learn')}
              onLogDiscrepancy={handleLogDiscrepancy}
            />
          )}

          {activeTab === 'logs' && (
            <ErrorLogView
              profiles={profiles}
              errorLogs={errorLogs}
              onRefresh={loadAllData}
              prefill={logPrefill}
              onClearPrefill={() => setLogPrefill(null)}
            />
          )}
        </main>
      </div>

      <BackupModal
        isOpen={isBackupOpen}
        onClose={() => setIsBackupOpen(false)}
        profileCount={profiles.length}
        errorLogCount={errorLogs.length}
        onDataChanged={loadAllData}
      />
    </div>
  );
}
