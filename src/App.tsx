import { useCallback, useEffect, useState } from 'react';
import {
  AlertTriangle,
  ChevronLeft,
  ChevronRight,
  ClipboardList,
  Database,
  FilePlus2,
  FileSpreadsheet,
  FlaskConical,
  LayoutDashboard,
  LogOut,
  Menu,
  Plus,
  RefreshCw,
  Users,
  X,
} from 'lucide-react';
import type {
  ConfirmedDiscrepancyRule,
  CustomerProfile,
  ErrorLogEntry,
  OverviewRawAnalyticsSession,
} from './types/domain';
import {
  ensureDefaultGlobalRulesCloud,
  getAllConfirmedRulesCloud,
  getAllErrorLogsCloud,
  getAllProfilesCloud,
  getCloudFallbackStatus,
  resetCloudFallbackStatus,
  subscribeCloudFallback,
  syncLocalDataToCloudOnLogin,
  type CloudSyncFallbackStatus,
} from './storage/cloudStorage';
import { useAuth } from './contexts/AuthContext';
import { DashboardOverviewView } from './components/DashboardOverviewView';
import { LearnCustomerView } from './components/LearnCustomerView';
import { ExportStatementView } from './components/ExportStatementView';
import { ProfilesSelfTestView } from './components/ProfilesSelfTestView';
import { ErrorLogView } from './components/ErrorLogView';
import { BackupModal } from './components/BackupModal';
import { TeamMembersModal } from './components/TeamMembersModal';

type WorkspaceTab = 'overview' | 'export' | 'learn' | 'profiles' | 'logs';

export default function App() {
  const {
    accessState,
    isAdmin,
    isLocalFallbackMode,
    user,
    signOutUser,
    exitLocalFallbackMode,
  } = useAuth();
  const [activeTab, setActiveTab] = useState<WorkspaceTab>('overview');
  const [profiles, setProfiles] = useState<CustomerProfile[]>([]);
  const [errorLogs, setErrorLogs] = useState<ErrorLogEntry[]>([]);
  const [confirmedRules, setConfirmedRules] = useState<ConfirmedDiscrepancyRule[]>([]);
  const [selectedProfileMkh, setSelectedProfileMkh] = useState<string | null>(null);
  const [logPrefill, setLogPrefill] = useState<Partial<ErrorLogEntry> | null>(null);
  const [isBackupOpen, setIsBackupOpen] = useState(false);
  const [isTeamOpen, setIsTeamOpen] = useState(false);
  const [dbError, setDbError] = useState<string | null>(null);
  const [fallbackStatus, setFallbackStatus] = useState<CloudSyncFallbackStatus>(() =>
    getCloudFallbackStatus()
  );
  const [fallbackDismissed, setFallbackDismissed] = useState(false);
  const [retryingCloud, setRetryingCloud] = useState(false);
  const [migrationNotice, setMigrationNotice] = useState<string | null>(null);
  const [initialLoaded, setInitialLoaded] = useState(false);
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [overviewRawSession, setOverviewRawSession] =
    useState<OverviewRawAnalyticsSession | null>(null);

  useEffect(() => {
    return subscribeCloudFallback((nextStatus) => {
      setFallbackStatus(nextStatus);
      if (nextStatus.active) {
        setFallbackDismissed(false);
      }
    });
  }, []);

  const loadAllData = useCallback(async () => {
    if (accessState !== 'authorized' && !isLocalFallbackMode) return;
    try {
      if (!initialLoaded) {
        const syncRes = await syncLocalDataToCloudOnLogin();
        if (syncRes.uploadedProfiles > 0 || syncRes.uploadedLogs > 0) {
          setMigrationNotice(
            `Đã tự động đồng bộ ${syncRes.uploadedProfiles} hồ sơ và ${syncRes.uploadedLogs} nhật ký từ trình duyệt lên kho Firebase nhóm.`
          );
        }
      }
      const initialLogs = await getAllErrorLogsCloud();
      await ensureDefaultGlobalRulesCloud(initialLogs);
      const [loadedProfiles, loadedLogs, loadedConfirmedRules] = await Promise.all([
        getAllProfilesCloud(),
        getAllErrorLogsCloud(),
        getAllConfirmedRulesCloud(),
      ]);
      setProfiles(loadedProfiles);
      setErrorLogs(loadedLogs);
      setConfirmedRules(loadedConfirmedRules);
      setDbError(null);
      if (!initialLoaded && loadedProfiles.length > 0) {
        setSelectedProfileMkh(loadedProfiles[0].mkh);
      }
      setInitialLoaded(true);
    } catch (err) {
      setDbError(
        err instanceof Error ? err.message : 'Không thể đồng bộ dữ liệu từ Firebase Firestore.'
      );
      setInitialLoaded(true);
    }
  }, [accessState, isLocalFallbackMode, initialLoaded]);

  useEffect(() => {
    if (accessState === 'authorized' || isLocalFallbackMode) {
      void loadAllData();
    }
  }, [accessState, isLocalFallbackMode, loadAllData]);

  async function handleRetryFirebase() {
    setRetryingCloud(true);
    setFallbackDismissed(false);
    try {
      resetCloudFallbackStatus();
      await exitLocalFallbackMode();
      await loadAllData();
    } finally {
      setRetryingCloud(false);
    }
  }

  function handleNavigate(tab: WorkspaceTab) {
    setActiveTab(tab);
    setMobileMenuOpen(false);
  }

  function handleLogDiscrepancy(prefill: Partial<ErrorLogEntry>) {
    setLogPrefill(prefill);
    setActiveTab('logs');
    setMobileMenuOpen(false);
  }

  function handleSelectProfileFromSidebar(mkh: string) {
    setSelectedProfileMkh(mkh);
    setActiveTab('profiles');
    setMobileMenuOpen(false);
  }

  const navItems: {
    id: WorkspaceTab;
    label: string;
    icon: typeof LayoutDashboard;
    badge?: number;
  }[] = [
    { id: 'overview', label: 'Tổng quan', icon: LayoutDashboard },
    { id: 'learn', label: 'Học khách hàng', icon: FilePlus2 },
    { id: 'export', label: 'Xuất bảng kê', icon: FileSpreadsheet },
    { id: 'profiles', label: 'Tự kiểm tra', icon: FlaskConical },
    {
      id: 'logs',
      label: 'Nhật ký sai sót',
      icon: ClipboardList,
      badge: errorLogs.length > 0 ? errorLogs.length : undefined,
    },
  ];

  const renderSidebarContent = (isMobileDrawer: boolean) => {
    const isCompact = !isMobileDrawer && sidebarCollapsed;

    return (
      <div className="flex h-full flex-col justify-between bg-white">
        {/* Top Brand + Primary Nav */}
        <div className="p-4">
          <div
            className={`flex items-center ${
              isCompact ? 'justify-center' : 'justify-between gap-2'
            } border-b border-[#E5ECF2] pb-4`}
          >
            <button
              type="button"
              onClick={() => handleNavigate('overview')}
              className="flex items-center gap-2.5 text-left min-w-0"
            >
              <span className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#F26522] text-white shadow-xs">
                <svg viewBox="0 0 24 24" className="h-4 w-4" fill="none" aria-hidden="true">
                  <path
                    d="M4 7.5L12 3.5L20 7.5V16.5L12 20.5L4 16.5V7.5Z"
                    stroke="currentColor"
                    strokeWidth="2"
                    strokeLinejoin="round"
                  />
                  <path
                    d="M12 12L20 7.5M12 12V20.5M12 12L4 7.5"
                    stroke="#FFFFFF"
                    strokeWidth="2"
                    strokeLinecap="round"
                  />
                </svg>
              </span>
              {!isCompact && (
                <span className="font-display text-[15px] font-bold tracking-tight text-[#004A70] truncate">
                  Đối soát bảng kê
                </span>
              )}
            </button>

            {isMobileDrawer ? (
              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                className="flex h-9 w-9 items-center justify-center rounded-xl border border-[#E5ECF2] text-[#004A70] hover:bg-[#EDF4F8]"
                aria-label="Đóng menu"
              >
                <X className="h-4 w-4" />
              </button>
            ) : (
              <button
                type="button"
                onClick={() => setSidebarCollapsed((prev) => !prev)}
                className="hidden lg:flex h-7 w-7 shrink-0 items-center justify-center rounded-lg border border-[#E5ECF2] text-[#004A70] hover:bg-[#EDF4F8] transition-colors"
                aria-label={sidebarCollapsed ? 'Mở rộng thanh bên' : 'Thu gọn thanh bên'}
                title={sidebarCollapsed ? 'Mở rộng' : 'Thu gọn'}
              >
                {sidebarCollapsed ? (
                  <ChevronRight className="h-3.5 w-3.5" />
                ) : (
                  <ChevronLeft className="h-3.5 w-3.5" />
                )}
              </button>
            )}
          </div>

          {/* Primary Navigation — Deep GHN Navy (#004A70) text & icons matching portal reference */}
          <nav className="mt-3 space-y-1" aria-label="Điều hướng chính">
            {navItems.map((item) => {
              const Icon = item.icon;
              const active = activeTab === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => handleNavigate(item.id)}
                  title={isCompact ? item.label : undefined}
                  className={`flex w-full min-h-[42px] items-center ${
                    isCompact ? 'justify-center px-2' : 'justify-between gap-3 px-3'
                  } rounded-xl py-2 text-sm transition-colors ${
                    active
                      ? 'bg-[#EDF4F8] font-semibold text-[#004A70]'
                      : 'font-medium text-[#004A70]/90 hover:bg-[#F7F9FB] hover:text-[#004A70]'
                  }`}
                >
                  <span className="flex items-center gap-3 min-w-0">
                    <Icon className="h-[18px] w-[18px] shrink-0 text-[#004A70]" />
                    {!isCompact && (
                      <span className="truncate whitespace-nowrap">{item.label}</span>
                    )}
                  </span>
                  {!isCompact && item.badge !== undefined && (
                    <span className="font-mono text-[11px] font-semibold text-[#F26522] tabular-nums-mono">
                      {item.badge}
                    </span>
                  )}
                </button>
              );
            })}
          </nav>

          {/* Learned Customer Profiles Quick Reference */}
          {!isCompact && (
            <div className="mt-6 border-t border-[#E5ECF2] pt-4">
              <div className="flex items-center justify-between px-1">
                <h2 className="text-xs font-semibold text-[#004A70]/80">
                  Hồ sơ đã học ({profiles.length})
                </h2>
                <button
                  type="button"
                  onClick={() => handleNavigate('learn')}
                  className="inline-flex items-center gap-0.5 text-xs font-semibold text-[#F26522] hover:underline whitespace-nowrap shrink-0"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Thêm
                </button>
              </div>

              {profiles.length === 0 ? (
                <p className="mt-2.5 px-1 text-xs leading-relaxed text-[#64748B]">
                  Chưa có khách hàng nào. Hãy tải file Excel mẫu ở mục Học khách hàng.
                </p>
              ) : (
                <ul className="mt-2.5 max-h-[260px] space-y-1 overflow-y-auto pr-0.5">
                  {profiles.map((p) => {
                    const isSelected =
                      selectedProfileMkh === p.mkh && activeTab === 'profiles';
                    return (
                      <li key={p.mkh}>
                        <button
                          type="button"
                          onClick={() => handleSelectProfileFromSidebar(p.mkh)}
                          className={`w-full rounded-xl px-2.5 py-2 text-left transition-colors ${
                            isSelected
                              ? 'bg-[#EDF4F8] text-[#004A70]'
                              : 'hover:bg-[#F7F9FB] text-[#0F172A]'
                          }`}
                        >
                          <div className="truncate text-xs font-medium text-[#004A70]">
                            {p.customerName}
                          </div>
                          <div className="mt-0.5 flex items-center gap-1.5 text-[11px] text-[#64748B] tabular-nums-mono">
                            <span className="font-mono font-semibold text-[#004A70]">
                              {p.mkh}
                            </span>
                            <span>·</span>
                            <span>{p.formulaColumns.length} cột phí</span>
                          </div>
                        </button>
                      </li>
                    );
                  })}
                </ul>
              )}
            </div>
          )}
        </div>

        {/* Bottom Utility Actions */}
        <div className="border-t border-[#E5ECF2] p-4 space-y-2">
          {isAdmin && (
            <button
              type="button"
              onClick={() => {
                setIsTeamOpen(true);
                setMobileMenuOpen(false);
              }}
              title={isCompact ? 'Thành viên nhóm' : undefined}
              className={`flex w-full min-h-[40px] items-center ${
                isCompact ? 'justify-center px-2' : 'gap-2.5 px-3'
              } rounded-xl border border-[#D2DDE6] bg-white py-2 text-xs font-semibold text-[#004A70] hover:bg-[#EDF4F8] hover:border-[#004A70]/40 transition-colors whitespace-nowrap`}
            >
              <Users className="h-4 w-4 shrink-0 text-[#004A70]" />
              {!isCompact && <span>Thành viên nhóm</span>}
            </button>
          )}
          <button
            type="button"
            onClick={() => {
              setIsBackupOpen(true);
              setMobileMenuOpen(false);
            }}
            title={isCompact ? 'Sao lưu JSON' : undefined}
            className={`flex w-full min-h-[40px] items-center ${
              isCompact ? 'justify-center px-2' : 'gap-2.5 px-3'
            } rounded-xl border border-[#D2DDE6] bg-white py-2 text-xs font-semibold text-[#004A70] hover:bg-[#EDF4F8] hover:border-[#004A70]/40 transition-colors whitespace-nowrap`}
          >
            <Database className="h-4 w-4 shrink-0 text-[#F26522]" />
            {!isCompact && <span>Sao lưu & Khôi phục JSON</span>}
          </button>

          <div
            className={`flex items-center ${
              isCompact ? 'justify-center' : 'justify-between gap-2 px-1'
            } pt-1`}
          >
            {!isCompact && (
              <div className="min-w-0">
                <div className="truncate text-[11px] font-medium text-[#004A70]">
                  {user?.email ?? 'Chưa đăng nhập Google'}
                </div>
                <div className="text-[10px] text-[#64748B]">
                  {fallbackStatus.active || isLocalFallbackMode
                    ? 'Đang lưu cục bộ (trình duyệt)'
                    : 'Đồng bộ nhóm qua Firebase'}
                </div>
              </div>
            )}
            <button
              type="button"
              onClick={() => void signOutUser()}
              title={user ? 'Đăng xuất' : 'Quay lại màn hình đăng nhập'}
              aria-label="Đăng xuất tài khoản Google"
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-[#E5ECF2] text-[#64748B] hover:bg-[#EDF4F8] hover:text-[#004A70] transition-colors"
            >
              <LogOut className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      </div>
    );
  };

  return (
    <div className="min-h-screen bg-[#F7F9FB] text-[#0F172A] flex flex-col">
      {/* Mobile Compact Header (< 1024px) — <= 15% mobile height cap */}
      <header className="sticky top-0 z-30 flex h-14 items-center justify-between gap-4 border-b border-[#E5ECF2] bg-white px-4 lg:hidden">
        <div className="flex items-center gap-3 min-w-0">
          <button
            type="button"
            onClick={() => setMobileMenuOpen(true)}
            className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl border border-[#E5ECF2] bg-white text-[#004A70] hover:bg-[#EDF4F8]"
            aria-label="Mở menu điều hướng"
          >
            <Menu className="h-5 w-5" />
          </button>
          <button
            type="button"
            onClick={() => handleNavigate('overview')}
            className="font-display text-base font-bold tracking-tight text-[#004A70] truncate"
          >
            Đối soát bảng kê
          </button>
        </div>

        <button
          type="button"
          onClick={() => setIsBackupOpen(true)}
          className="inline-flex min-h-[38px] items-center gap-1.5 rounded-xl bg-[#F26522] px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-[#DA5516] whitespace-nowrap shrink-0 transition-colors"
        >
          <Database className="h-3.5 w-3.5" />
          Sao lưu
        </button>
      </header>

      {/* Mobile Slide-Over Left Drawer */}
      {mobileMenuOpen && (
        <div className="fixed inset-0 z-50 flex lg:hidden" role="dialog" aria-modal="true">
          <div
            className="fixed inset-0 bg-slate-900/40 backdrop-blur-[1px]"
            onClick={() => setMobileMenuOpen(false)}
          />
          <aside className="relative z-10 h-full w-[280px] max-w-[85vw] border-r border-[#E5ECF2] bg-white shadow-xl">
            {renderSidebarContent(true)}
          </aside>
        </div>
      )}

      {/* Main Application Shell: White Left Sidebar + Cool Light Gray Canvas */}
      <div className="mx-auto flex w-full max-w-[1480px] flex-1">
        {/* Desktop White Sidebar */}
        <aside
          className={`hidden lg:block shrink-0 border-r border-[#E5ECF2] bg-white transition-all duration-200 ${
            sidebarCollapsed ? 'w-[76px]' : 'w-[260px]'
          } sticky top-0 h-screen overflow-y-auto`}
        >
          {renderSidebarContent(false)}
        </aside>

        {/* Main Viewport */}
        <main className="min-w-0 flex-1 bg-[#F7F9FB] p-4 sm:p-6 lg:p-7">
          {migrationNotice && (
            <div className="mb-5 flex items-center justify-between gap-3 rounded-2xl border border-[#C7DBF0] bg-[#EDF4F8] px-4 py-3 text-sm text-[#004A70]">
              <span>{migrationNotice}</span>
              <button
                type="button"
                onClick={() => setMigrationNotice(null)}
                className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg hover:bg-white/70"
                aria-label="Đóng thông báo"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
          )}

          {(fallbackStatus.active || isLocalFallbackMode) && !fallbackDismissed && (
            <div className="mb-5 flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-[#FED7AA] bg-[#FFF4ED] px-4 py-3 text-xs sm:text-sm text-[#9A3412]">
              <div className="flex items-start gap-2.5 min-w-0 flex-1">
                <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#F26522]" />
                <div className="min-w-0">
                  <div className="font-semibold text-[#9A3412]">
                    Đang chạy ở chế độ dữ liệu cục bộ
                  </div>
                  <p className="mt-0.5 text-xs leading-relaxed text-[#9A3412]/90">
                    {fallbackStatus.message ??
                      'Dữ liệu đang được đọc và lưu trực tiếp trên trình duyệt (IndexedDB).'}
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                {user ? (
                  <button
                    type="button"
                    disabled={retryingCloud}
                    onClick={() => void handleRetryFirebase()}
                    className="inline-flex min-h-[34px] items-center gap-1.5 rounded-xl border border-[#F26522]/30 bg-white px-3 py-1.5 text-xs font-semibold text-[#004A70] hover:bg-[#EDF4F8] disabled:opacity-60 transition-colors whitespace-nowrap"
                  >
                    <RefreshCw className={`h-3.5 w-3.5 ${retryingCloud ? 'animate-spin' : ''}`} />
                    {retryingCloud ? 'Đang thử lại...' : 'Thử kết nối lại Firebase'}
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={() => void signOutUser()}
                    className="inline-flex min-h-[34px] items-center gap-1.5 rounded-xl border border-[#F26522]/30 bg-white px-3 py-1.5 text-xs font-semibold text-[#004A70] hover:bg-[#EDF4F8] transition-colors whitespace-nowrap"
                  >
                    Đăng nhập Firebase
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setFallbackDismissed(true)}
                  className="flex h-7 w-7 items-center justify-center rounded-lg hover:bg-white/70"
                  aria-label="Ẩn cảnh báo chế độ cục bộ"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
            </div>
          )}

          {dbError && (
            <div className="mb-5 rounded-2xl border border-[#FED7AA] bg-[#FFF4ED] p-4 text-sm text-[#9A3412]">
              Lỗi đồng bộ Firebase: {dbError}
            </div>
          )}

          {activeTab === 'overview' && (
            <DashboardOverviewView
              profiles={profiles}
              errorLogs={errorLogs}
              confirmedRules={confirmedRules}
              overviewRawSession={overviewRawSession}
              onUpdateOverviewRawSession={setOverviewRawSession}
              onGoToLearn={() => handleNavigate('learn')}
              onOpenBackup={() => setIsBackupOpen(true)}
              onSelectProfileForTest={(mkh) => {
                setSelectedProfileMkh(mkh);
                handleNavigate('profiles');
              }}
            />
          )}

          {activeTab === 'learn' && (
            <LearnCustomerView
              existingProfiles={profiles}
              confirmedRules={confirmedRules}
              onProfileSaved={async (saved) => {
                setSelectedProfileMkh(saved.mkh);
                await loadAllData();
              }}
              onGoToProfiles={() => handleNavigate('profiles')}
            />
          )}

          {activeTab === 'export' && (
            <ExportStatementView
              profiles={profiles}
              errorLogs={errorLogs}
              onGoToLearn={() => handleNavigate('learn')}
              onLogDiscrepancy={handleLogDiscrepancy}
              onErrorLogsSaved={loadAllData}
            />
          )}

          {activeTab === 'profiles' && (
            <ProfilesSelfTestView
              profiles={profiles}
              confirmedRules={confirmedRules}
              selectedMkh={selectedProfileMkh}
              onSelectMkh={setSelectedProfileMkh}
              onRefresh={loadAllData}
              onGoToLearn={() => handleNavigate('learn')}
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

      {isAdmin && (
        <TeamMembersModal
          isOpen={isTeamOpen}
          onClose={() => setIsTeamOpen(false)}
        />
      )}
    </div>
  );
}
