import { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowUpRight,
  CheckCircle2,
  ChevronRight,
  FileSpreadsheet,
  Plus,
  Upload,
} from 'lucide-react';
import type {
  ConfirmedDiscrepancyRule,
  CustomerProfile,
  ErrorLogEntry,
  OverviewRawAnalyticsSession,
} from '../types/domain';
import { formatViNumber } from '../engine/formulaUtils';
import { computeEffectiveProfileCalibration } from '../engine/confirmedRules';
import { OverviewRevenueSection } from './OverviewRevenueSection';

interface DashboardOverviewViewProps {
  profiles: CustomerProfile[];
  errorLogs: ErrorLogEntry[];
  confirmedRules?: ConfirmedDiscrepancyRule[];
  overviewRawSession: OverviewRawAnalyticsSession | null;
  onUpdateOverviewRawSession: (next: OverviewRawAnalyticsSession | null) => void;
  onGoToLearn: () => void;
  onOpenBackup: () => void;
  onSelectProfileForTest: (mkh: string) => void;
}

interface ProfileAnalyticsRow {
  mkh: string;
  customerName: string;
  rowsCount: number;
  formulaColsCount: number;
  consistentColsCount: number;
  supportedColsCount: number;
  totalChecked: number;
  matchedCount: number;
  mismatchedCount: number;
  matchRate: number | null;
  warningCount: number;
  logCount: number;
  bkMode: 'summary' | 'detail' | 'hybrid';
  refSheetsCount: number;
  isReady: boolean;
  updatedAt: string;
}

export function DashboardOverviewView({
  profiles,
  errorLogs,
  confirmedRules = [],
  overviewRawSession,
  onUpdateOverviewRawSession,
  onGoToLearn,
  onOpenBackup,
  onSelectProfileForTest,
}: DashboardOverviewViewProps) {
  const [selectedMkhFilter, setSelectedMkhFilter] = useState<string>('ALL');
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);
  const triggerRawUploadRef = useRef<(() => void) | null>(null);

  const filteredProfiles = useMemo(() => {
    if (selectedMkhFilter === 'ALL') return profiles;
    return profiles.filter((p) => p.mkh === selectedMkhFilter);
  }, [profiles, selectedMkhFilter]);

  const analytics = useMemo(() => {
    const logCountByMkh = new Map<string, number>();
    for (const log of errorLogs) {
      const key = log.mkh.trim().toLowerCase();
      logCountByMkh.set(key, (logCountByMkh.get(key) ?? 0) + 1);
    }

    const rows: ProfileAnalyticsRow[] = filteredProfiles.map((p) => {
      const formulaColsCount = p.formulaColumns.length;
      const consistentColsCount = p.formulaColumns.filter((fc) => fc.isConsistent).length;
      const supportedColsCount = p.formulaColumns.filter(
        (fc) => fc.unsupportedFunctions.length === 0
      ).length;
      const inconsistentRowSum = p.formulaColumns.reduce(
        (acc, fc) => acc + fc.inconsistentRows.length,
        0
      );

      const effective = computeEffectiveProfileCalibration(p, confirmedRules);
      const totalChecked = effective.totalChecked;
      const matchedCount = effective.matchedCount;
      const mismatchedCount = effective.mismatchedCount;
      const matchRate = effective.matchRate;

      const warningCount =
        effective.effectiveWarnings.length +
        p.bkMeta.fixedRangeWarnings.length +
        (inconsistentRowSum > 0 ? 1 : 0);
      const logCount = logCountByMkh.get(p.mkh.trim().toLowerCase()) ?? 0;

      const hasUnsupported = supportedColsCount < formulaColsCount;
      const isReady =
        formulaColsCount > 0 &&
        !hasUnsupported &&
        (matchRate === null || matchRate >= 95) &&
        mismatchedCount === 0;

      return {
        mkh: p.mkh,
        customerName: p.customerName,
        rowsCount: p.rawRowCountInLearnedFile,
        formulaColsCount,
        consistentColsCount,
        supportedColsCount,
        totalChecked,
        matchedCount,
        mismatchedCount,
        matchRate,
        warningCount,
        logCount,
        bkMode: p.bkMeta.mode,
        refSheetsCount: p.referenceSheetNames.length,
        isReady,
        updatedAt: p.updatedAt,
      };
    });

    const totalProfiles = rows.length;
    const totalDataRows = rows.reduce((s, r) => s + r.rowsCount, 0);
    const totalFormulaCols = rows.reduce((s, r) => s + r.formulaColsCount, 0);
    const totalConsistentCols = rows.reduce((s, r) => s + r.consistentColsCount, 0);
    const totalSupportedCols = rows.reduce((s, r) => s + r.supportedColsCount, 0);
    const totalCheckedCells = rows.reduce((s, r) => s + r.totalChecked, 0);
    const totalMatchedCells = rows.reduce((s, r) => s + r.matchedCount, 0);
    const totalMismatchedCells = rows.reduce((s, r) => s + r.mismatchedCount, 0);
    const totalWarnings = rows.reduce((s, r) => s + r.warningCount, 0);
    const totalRelatedLogs = rows.reduce((s, r) => s + r.logCount, 0);
    const totalRefSheets = rows.reduce((s, r) => s + r.refSheetsCount, 0);
    const readyProfiles = rows.filter((r) => r.isReady).length;
    const calibratedProfiles = rows.filter((r) => r.totalChecked > 0).length;

    const overallMatchPct =
      totalCheckedCells > 0
        ? Math.round((totalMatchedCells / totalCheckedCells) * 1000) / 10
        : null;
    const consistencyPct =
      totalFormulaCols > 0 ? Math.round((totalConsistentCols / totalFormulaCols) * 100) : 0;
    const readinessPct =
      totalProfiles > 0 ? Math.round((readyProfiles / totalProfiles) * 100) : 0;

    let bkSummaryCount = 0;
    let bkDetailCount = 0;
    let bkHybridCount = 0;
    let profilesWithAlerts = 0;
    for (const r of rows) {
      if (r.bkMode === 'summary') bkSummaryCount++;
      else if (r.bkMode === 'detail') bkDetailCount++;
      else bkHybridCount++;
      if (r.warningCount > 0 || r.mismatchedCount > 0) profilesWithAlerts++;
    }

    return {
      rows,
      totalProfiles,
      totalDataRows,
      totalFormulaCols,
      totalConsistentCols,
      totalSupportedCols,
      totalCheckedCells,
      totalMatchedCells,
      totalMismatchedCells,
      totalWarnings,
      totalRelatedLogs,
      totalRefSheets,
      readyProfiles,
      calibratedProfiles,
      overallMatchPct,
      consistencyPct,
      readinessPct,
      bkSummaryCount,
      bkDetailCount,
      bkHybridCount,
      profilesWithAlerts,
    };
  }, [filteredProfiles, errorLogs, confirmedRules]);

  // Chart series: up to 10 profiles sorted by rowsCount desc for readability
  const chartSeries = useMemo(() => {
    const items = [...analytics.rows].slice(0, 10);
    return items;
  }, [analytics.rows]);

  // Build smooth SVG path for Area/Line Chart
  const chartGeometry = useMemo(() => {
    const W = 640;
    const H = 200;
    const padL = 44;
    const padR = 18;
    const padT = 18;
    const padB = 28;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;

    if (chartSeries.length === 0) {
      return { W, H, padL, padR, padT, padB, plotW, plotH, points: [], primaryPath: '', areaPath: '', alertPath: '', maxY: 100 };
    }

    const maxRows = Math.max(
      10,
      ...chartSeries.map((c) => c.rowsCount)
    );
    const maxY = Math.ceil(maxRows / 10) * 10;

    const points = chartSeries.map((item, idx) => {
      const x =
        chartSeries.length === 1
          ? padL + plotW / 2
          : padL + (idx / (chartSeries.length - 1)) * plotW;
      const yRows = padT + plotH - (item.rowsCount / maxY) * plotH;
      const alertRatio = Math.min(1, (item.mismatchedCount + item.warningCount * 5) / Math.max(10, maxY * 0.4));
      const yAlert = padT + plotH - alertRatio * plotH;
      return {
        x,
        yRows,
        yAlert,
        item,
      };
    });

    const buildSmoothPath = (pts: { x: number; y: number }[]) => {
      if (pts.length === 0) return '';
      if (pts.length === 1) {
        return `M ${pts[0].x - 24} ${pts[0].y} L ${pts[0].x + 24} ${pts[0].y}`;
      }
      let d = `M ${pts[0].x.toFixed(1)} ${pts[0].y.toFixed(1)}`;
      for (let i = 0; i < pts.length - 1; i++) {
        const p0 = pts[i];
        const p1 = pts[i + 1];
        const cx = ((p0.x + p1.x) / 2).toFixed(1);
        d += ` C ${cx} ${p0.y.toFixed(1)}, ${cx} ${p1.y.toFixed(1)}, ${p1.x.toFixed(1)} ${p1.y.toFixed(1)}`;
      }
      return d;
    };

    const primaryPts = points.map((p) => ({ x: p.x, y: p.yRows }));
    const alertPts = points.map((p) => ({ x: p.x, y: p.yAlert }));
    const primaryPath = buildSmoothPath(primaryPts);
    const alertPath = buildSmoothPath(alertPts);

    const firstX = points.length === 1 ? points[0].x - 24 : points[0].x;
    const lastX = points.length === 1 ? points[0].x + 24 : points[points.length - 1].x;
    const baseY = padT + plotH;
    const areaPath = `${primaryPath} L ${lastX.toFixed(1)} ${baseY.toFixed(1)} L ${firstX.toFixed(1)} ${baseY.toFixed(1)} Z`;

    return {
      W,
      H,
      padL,
      padR,
      padT,
      padB,
      plotW,
      plotH,
      points,
      primaryPath,
      areaPath,
      alertPath,
      maxY,
    };
  }, [chartSeries]);

  const activePoint =
    hoveredIdx !== null && chartGeometry.points[hoveredIdx]
      ? chartGeometry.points[hoveredIdx]
      : chartGeometry.points[chartGeometry.points.length - 1] ?? null;

  // Funnel stages for "Chuẩn hóa công thức" (inspired by segmented bar chart in reference)
  const funnelStages = useMemo(() => {
    const total = Math.max(1, analytics.totalFormulaCols);
    const consistent = analytics.totalConsistentCols;
    const supported = analytics.totalSupportedCols;
    const matchedRatio =
      analytics.overallMatchPct !== null ? analytics.overallMatchPct / 100 : 1;
    const matchedEstimate = Math.round(total * matchedRatio);

    return [
      {
        label: 'Tổng cột AP+',
        count: analytics.totalFormulaCols,
        pct: analytics.totalFormulaCols > 0 ? 100 : 0,
      },
      {
        label: 'Đồng nhất dòng',
        count: consistent,
        pct: analytics.totalFormulaCols > 0 ? Math.round((consistent / total) * 100) : 0,
      },
      {
        label: 'Hàm hỗ trợ',
        count: supported,
        pct: analytics.totalFormulaCols > 0 ? Math.round((supported / total) * 100) : 0,
      },
      {
        label: 'Khớp kiểm thử',
        count: analytics.totalCheckedCells > 0 ? analytics.totalMatchedCells : analytics.readyProfiles,
        pct:
          analytics.overallMatchPct !== null
            ? Math.round(analytics.overallMatchPct)
            : analytics.readinessPct,
        isCells: analytics.totalCheckedCells > 0,
        fallbackPct: Math.round((matchedEstimate / total) * 100),
      },
    ];
  }, [analytics]);

  // Semi-circle gauge geometry
  const gaugeRadius = 74;
  const gaugeCircumference = Math.PI * gaugeRadius;
  const gaugeOffset =
    gaugeCircumference - (analytics.readinessPct / 100) * gaugeCircumference;

  return (
    <div className="space-y-6">
      {/* Page Title & Clean Controls */}
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <h1 className="font-display text-2xl sm:text-[26px] font-bold tracking-tight text-[#004A70]">
            Tổng quan hồ sơ
          </h1>
          <p className="mt-1 text-sm text-[#64748B]">
            Chỉ số tổng hợp từ các hồ sơ khách hàng đã học và kết quả hiệu chuẩn công thức.
          </p>
        </div>

        {profiles.length > 0 && (
          <div className="flex flex-wrap items-center gap-2.5">
            <select
              value={selectedMkhFilter}
              onChange={(e) => {
                setSelectedMkhFilter(e.target.value);
                setHoveredIdx(null);
              }}
              aria-label="Lọc theo hồ sơ khách hàng"
              className="ghn-input min-h-[40px] border-[#004A70]/35 px-3.5 py-2 text-sm font-medium text-[#004A70]"
            >
              <option value="ALL">Tất cả hồ sơ ({profiles.length})</option>
              {profiles.map((p) => (
                <option key={p.mkh} value={p.mkh}>
                  {p.mkh} — {p.customerName}
                </option>
              ))}
            </select>

            <button
              type="button"
              onClick={() => triggerRawUploadRef.current?.()}
              className="inline-flex min-h-[40px] items-center gap-2 rounded-xl border border-[#004A70] bg-white px-4 py-2 text-sm font-semibold text-[#004A70] hover:bg-[#EDF4F8] transition-colors whitespace-nowrap shrink-0"
            >
              <Upload className="h-4 w-4" />
              Import Raw
            </button>

            <button
              type="button"
              onClick={onGoToLearn}
              className="inline-flex min-h-[40px] items-center gap-2 rounded-xl bg-[#F26522] px-4 py-2 text-sm font-semibold text-white hover:bg-[#DA5516] transition-colors whitespace-nowrap shrink-0"
            >
              <Plus className="h-4 w-4" />
              Học khách hàng
            </button>
          </div>
        )}
      </div>

      {/* Empty State */}
      {profiles.length === 0 ? (
        <div className="ghn-card p-8 sm:p-12 text-center">
          <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-2xl bg-[#EDF4F8] text-[#004A70]">
            <FileSpreadsheet className="h-6 w-6" />
          </div>
          <h2 className="mt-4 font-display text-lg font-bold text-[#004A70]">
            Chưa có dữ liệu hồ sơ đã học
          </h2>
          <p className="mx-auto mt-1.5 max-w-md text-sm leading-relaxed text-[#64748B]">
            Tải lên file Excel tháng trước của khách hàng đầu tiên hoặc khôi phục từ tệp sao lưu JSON để xem báo cáo phân tích tại đây.
          </p>
          <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
            <button
              type="button"
              onClick={onGoToLearn}
              className="inline-flex min-h-[44px] items-center gap-2 rounded-xl bg-[#004A70] px-5 py-2.5 text-sm font-semibold text-white hover:bg-[#003856] transition-colors whitespace-nowrap shrink-0"
            >
              <Plus className="h-4 w-4" />
              Học khách hàng đầu tiên
            </button>
            <button
              type="button"
              onClick={onOpenBackup}
              className="inline-flex min-h-[44px] items-center gap-2 rounded-xl bg-[#F26522] px-5 py-2.5 text-sm font-semibold text-white hover:bg-[#DA5516] transition-colors whitespace-nowrap shrink-0"
            >
              <Upload className="h-4 w-4" />
              Khôi phục từ JSON
            </button>
          </div>
        </div>
      ) : (
        <>
          {/* Row 1: 5 KPI Metric Cards */}
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-5">
            {/* KPI 1: Hồ sơ đã học */}
            <div className="ghn-card p-4 sm:p-5 flex flex-col justify-between">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-medium text-[#64748B]">Hồ sơ đã học</span>
                <span className="rounded-md bg-[#EDF4F8] px-2 py-0.5 text-[11px] font-semibold text-[#004A70] tabular-nums-mono">
                  {analytics.calibratedProfiles}/{analytics.totalProfiles} kiểm thử
                </span>
              </div>
              <div className="mt-3 flex items-baseline gap-2">
                <span className="text-2xl font-bold tracking-tight text-[#0F172A] tabular-nums-mono">
                  {formatViNumber(analytics.totalProfiles)}
                </span>
                <ArrowUpRight className="h-4 w-4 text-[#004A70]" />
              </div>
              <p className="mt-2 text-xs text-[#64748B] tabular-nums-mono">
                {formatViNumber(analytics.totalRefSheets)} sheet tham chiếu
              </p>
            </div>

            {/* KPI 2: Dòng dữ liệu mẫu */}
            <div className="ghn-card p-4 sm:p-5 flex flex-col justify-between">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-medium text-[#64748B]">Dòng dữ liệu mẫu</span>
                <span className="rounded-md bg-[#F1F5F9] px-2 py-0.5 text-[11px] font-semibold text-[#334155] tabular-nums-mono">
                  DATA BI
                </span>
              </div>
              <div className="mt-3 flex items-baseline gap-2">
                <span className="text-2xl font-bold tracking-tight text-[#0F172A] tabular-nums-mono">
                  {formatViNumber(analytics.totalDataRows)}
                </span>
              </div>
              <p className="mt-2 text-xs text-[#64748B] tabular-nums-mono">
                TB {formatViNumber(Math.round(analytics.totalDataRows / Math.max(1, analytics.totalProfiles)))} dòng/hồ sơ
              </p>
            </div>

            {/* KPI 3: Độ khớp tự kiểm tra */}
            <div className="ghn-card p-4 sm:p-5 flex flex-col justify-between">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-medium text-[#64748B]">Độ khớp công thức</span>
                {analytics.overallMatchPct === null ? (
                  <span className="rounded-md bg-[#F1F5F9] px-2 py-0.5 text-[11px] font-semibold text-[#64748B]">
                    Chưa đo
                  </span>
                ) : analytics.overallMatchPct >= 95 ? (
                  <span className="rounded-md bg-emerald-50 px-2 py-0.5 text-[11px] font-semibold text-[#16A34A]">
                    Đạt chuẩn
                  </span>
                ) : (
                  <span className="rounded-md bg-[#FFF4ED] px-2 py-0.5 text-[11px] font-semibold text-[#F26522]">
                    Có sai lệch
                  </span>
                )}
              </div>
              <div className="mt-3 flex items-baseline gap-2">
                <span className="text-2xl font-bold tracking-tight text-[#0F172A] tabular-nums-mono">
                  {analytics.overallMatchPct !== null ? `${analytics.overallMatchPct}%` : '—'}
                </span>
                {analytics.overallMatchPct !== null && (
                  analytics.overallMatchPct >= 95 ? (
                    <CheckCircle2 className="h-4 w-4 text-[#16A34A]" />
                  ) : (
                    <AlertTriangle className="h-4 w-4 text-[#F26522]" />
                  )
                )}
              </div>
              <p className="mt-2 text-xs text-[#64748B] tabular-nums-mono">
                {analytics.totalCheckedCells > 0
                  ? `${formatViNumber(analytics.totalMatchedCells)}/${formatViNumber(analytics.totalCheckedCells)} ô khớp`
                  : 'Chưa có dữ liệu hiệu chuẩn'}
              </p>
            </div>

            {/* KPI 4: Cột phí AP+ */}
            <div className="ghn-card p-4 sm:p-5 flex flex-col justify-between">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-medium text-[#64748B]">Cột phí đã học</span>
                <span className="rounded-md bg-[#EDF4F8] px-2 py-0.5 text-[11px] font-semibold text-[#004A70] tabular-nums-mono">
                  {analytics.consistencyPct}% đồng nhất
                </span>
              </div>
              <div className="mt-3 flex items-baseline gap-2">
                <span className="text-2xl font-bold tracking-tight text-[#0F172A] tabular-nums-mono">
                  {formatViNumber(analytics.totalFormulaCols)}
                </span>
              </div>
              <p className="mt-2 text-xs text-[#64748B] tabular-nums-mono">
                {formatViNumber(analytics.totalConsistentCols)}/{formatViNumber(analytics.totalFormulaCols)} cột đồng nhất
              </p>
            </div>

            {/* KPI 5: Cảnh báo & Nhật ký lỗi */}
            <div className="ghn-card p-4 sm:p-5 flex flex-col justify-between">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-medium text-[#64748B]">Cảnh báo & sai sót</span>
                {analytics.totalWarnings + analytics.totalRelatedLogs + analytics.totalMismatchedCells > 0 ? (
                  <span className="rounded-md bg-[#FFF4ED] px-2 py-0.5 text-[11px] font-semibold text-[#F26522]">
                    Cần rà soát
                  </span>
                ) : (
                  <span className="rounded-md bg-emerald-50 px-2 py-0.5 text-[11px] font-semibold text-[#16A34A]">
                    Sạch lỗi
                  </span>
                )}
              </div>
              <div className="mt-3 flex items-baseline gap-2">
                <span
                  className={`text-2xl font-bold tracking-tight tabular-nums-mono ${
                    analytics.totalWarnings + analytics.totalRelatedLogs + analytics.totalMismatchedCells > 0
                      ? 'text-[#F26522]'
                      : 'text-[#0F172A]'
                  }`}
                >
                  {formatViNumber(analytics.totalWarnings + analytics.totalRelatedLogs)}
                </span>
                {analytics.totalWarnings + analytics.totalRelatedLogs > 0 && (
                  <AlertTriangle className="h-4 w-4 text-[#F26522]" />
                )}
              </div>
              <p className="mt-2 text-xs text-[#64748B] tabular-nums-mono">
                {formatViNumber(analytics.totalWarnings)} cảnh báo · {formatViNumber(analytics.totalRelatedLogs)} nhật ký
              </p>
            </div>
          </div>

          {/* Row 2: 2-Column Analytical Charts */}
          <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
            {/* Left Chart: Quy mô & độ khớp theo hồ sơ */}
            <div className="ghn-card p-5 lg:col-span-7 flex flex-col justify-between">
              <div className="flex flex-wrap items-start justify-between gap-4">
                <div>
                  <h2 className="font-display text-base font-semibold text-[#0F172A]">
                    Quy mô dữ liệu & cảnh báo theo hồ sơ
                  </h2>
                  <p className="mt-0.5 text-xs text-[#64748B]">
                    So sánh số dòng DATA BI đã học và độ lệch công thức giữa các mã khách hàng
                  </p>
                </div>

                <div className="flex flex-wrap items-center gap-5">
                  <div>
                    <div className="flex items-center gap-1.5 text-[11px] font-medium text-[#64748B]">
                      <span className="inline-block h-2 w-2 rounded-xs bg-[#004A70]" />
                      <span>Tổng dòng mẫu</span>
                    </div>
                    <div className="mt-0.5 text-lg font-bold text-[#0F172A] tabular-nums-mono">
                      {formatViNumber(analytics.totalDataRows)}
                    </div>
                  </div>

                  <div>
                    <div className="flex items-center gap-1.5 text-[11px] font-medium text-[#64748B]">
                      <span className="inline-block h-2 w-2 rounded-xs bg-[#F26522]" />
                      <span>Ô lệch / Cảnh báo</span>
                    </div>
                    <div className="mt-0.5 text-lg font-bold text-[#0F172A] tabular-nums-mono">
                      {formatViNumber(analytics.totalMismatchedCells + analytics.totalWarnings)}
                    </div>
                  </div>
                </div>
              </div>

              <div className="relative mt-5">
                <svg
                  viewBox={`0 0 ${chartGeometry.W} ${chartGeometry.H}`}
                  className="w-full h-auto overflow-visible select-none"
                  role="img"
                  aria-label="Biểu đồ quy mô dòng dữ liệu và cảnh báo theo hồ sơ"
                >
                  <defs>
                    <linearGradient id="ghnNavyArea" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="0%" stopColor="#004A70" stopOpacity="0.16" />
                      <stop offset="100%" stopColor="#004A70" stopOpacity="0.01" />
                    </linearGradient>
                  </defs>

                  {/* Horizontal Gridlines */}
                  {[0, 0.25, 0.5, 0.75, 1].map((t, idx) => {
                    const y = chartGeometry.padT + chartGeometry.plotH * (1 - t);
                    const labelVal = Math.round(chartGeometry.maxY * t);
                    return (
                      <g key={idx}>
                        <line
                          x1={chartGeometry.padL}
                          y1={y}
                          x2={chartGeometry.W - chartGeometry.padR}
                          y2={y}
                          stroke="#EEF2F6"
                          strokeDasharray="3 3"
                          strokeWidth="1"
                        />
                        <text
                          x={chartGeometry.padL - 8}
                          y={y + 3}
                          textAnchor="end"
                          className="fill-[#94A3B8] text-[10px] font-mono"
                        >
                          {labelVal >= 1000 ? `${(labelVal / 1000).toFixed(1)}k` : labelVal}
                        </text>
                      </g>
                    );
                  })}

                  {/* Area + Curves */}
                  {chartGeometry.areaPath && (
                    <path d={chartGeometry.areaPath} fill="url(#ghnNavyArea)" />
                  )}
                  {chartGeometry.alertPath && (
                    <path
                      d={chartGeometry.alertPath}
                      fill="none"
                      stroke="#F26522"
                      strokeWidth="1.75"
                      strokeDasharray="4 3"
                    />
                  )}
                  {chartGeometry.primaryPath && (
                    <path
                      d={chartGeometry.primaryPath}
                      fill="none"
                      stroke="#004A70"
                      strokeWidth="2.25"
                      strokeLinecap="round"
                    />
                  )}

                  {/* Active Guide Line */}
                  {activePoint && (
                    <line
                      x1={activePoint.x}
                      y1={chartGeometry.padT}
                      x2={activePoint.x}
                      y2={chartGeometry.padT + chartGeometry.plotH}
                      stroke="#CBD5E1"
                      strokeWidth="1"
                    />
                  )}

                  {/* Interactive Points & X Labels */}
                  {chartGeometry.points.map((pt, idx) => {
                    const isActive = activePoint?.item.mkh === pt.item.mkh;
                    return (
                      <g
                        key={pt.item.mkh}
                        className="cursor-pointer"
                        onMouseEnter={() => setHoveredIdx(idx)}
                        onClick={() => setHoveredIdx(idx)}
                      >
                        {/* Invisible wide hit column */}
                        <rect
                          x={pt.x - 22}
                          y={chartGeometry.padT}
                          width={44}
                          height={chartGeometry.plotH + 24}
                          fill="transparent"
                        />
                        <circle
                          cx={pt.x}
                          cy={pt.yRows}
                          r={isActive ? 5 : 3}
                          fill={isActive ? '#004A70' : '#FFFFFF'}
                          stroke="#004A70"
                          strokeWidth="2"
                        />
                        {(pt.item.mismatchedCount > 0 || pt.item.warningCount > 0) && (
                          <circle
                            cx={pt.x}
                            cy={pt.yAlert}
                            r={isActive ? 4 : 2.5}
                            fill="#F26522"
                          />
                        )}
                        <text
                          x={pt.x}
                          y={chartGeometry.H - 6}
                          textAnchor="middle"
                          className={`text-[10px] font-mono ${
                            isActive ? 'fill-[#004A70] font-semibold' : 'fill-[#64748B]'
                          }`}
                        >
                          {pt.item.mkh.length > 8 ? `${pt.item.mkh.slice(0, 7)}…` : pt.item.mkh}
                        </text>
                      </g>
                    );
                  })}
                </svg>

                {/* Active Point Floating Summary Bar */}
                {activePoint && (
                  <div className="mt-3 flex flex-wrap items-center justify-between gap-2 rounded-xl border border-[#E5ECF2] bg-[#F7F9FB] px-3.5 py-2 text-xs">
                    <div className="flex items-center gap-2 min-w-0">
                      <span className="font-mono font-semibold text-[#004A70]">
                        {activePoint.item.mkh}
                      </span>
                      <span className="truncate font-medium text-[#0F172A]">
                        {activePoint.item.customerName}
                      </span>
                    </div>
                    <div className="flex items-center gap-4 tabular-nums-mono text-[#475569]">
                      <span>
                        <strong className="text-[#0F172A]">
                          {formatViNumber(activePoint.item.rowsCount)}
                        </strong>{' '}
                        dòng
                      </span>
                      <span>
                        Khớp:{' '}
                        <strong className="text-[#004A70]">
                          {activePoint.item.matchRate !== null
                            ? `${activePoint.item.matchRate}%`
                            : 'Chưa đo'}
                        </strong>
                      </span>
                      <span>
                        Cảnh báo:{' '}
                        <strong
                          className={
                            activePoint.item.warningCount + activePoint.item.mismatchedCount > 0
                              ? 'text-[#F26522]'
                              : 'text-[#16A34A]'
                          }
                        >
                          {formatViNumber(activePoint.item.warningCount)}
                        </strong>
                      </span>
                    </div>
                  </div>
                )}
              </div>
            </div>

            {/* Right Chart: Segmented Vertical Funnel Bars (Chuẩn hóa công thức) */}
            <div className="ghn-card p-5 lg:col-span-5 flex flex-col justify-between">
              <div className="flex items-start justify-between gap-3">
                <div>
                  <h2 className="font-display text-base font-semibold text-[#0F172A]">
                    Chuẩn hóa công thức
                  </h2>
                  <p className="mt-0.5 text-xs text-[#64748B]">
                    Tỷ lệ đáp ứng từ cấu trúc cột phí AP+ đến kết quả tự kiểm tra
                  </p>
                </div>
                <div className="text-right shrink-0">
                  <div className="text-xs font-medium text-[#64748B]">Độ đồng nhất</div>
                  <div className="mt-0.5 flex items-center justify-end gap-1.5">
                    <span className="text-2xl font-bold text-[#0F172A] tabular-nums-mono">
                      {analytics.consistencyPct}%
                    </span>
                    <span className="rounded-md bg-[#EDF4F8] px-1.5 py-0.5 text-[11px] font-semibold text-[#004A70] tabular-nums-mono">
                      AP+
                    </span>
                  </div>
                </div>
              </div>

              {/* Segmented Pill Bars matching the reference screenshot */}
              <div className="mt-6 grid grid-cols-4 gap-3 items-end">
                {funnelStages.map((stage, sIdx) => {
                  const pct = Math.max(0, Math.min(100, stage.pct));
                  const barCount = 5;
                  const activeBars = Math.max(1, Math.round((pct / 100) * 10));
                  const hasGap = pct < 100;
                  return (
                    <div key={stage.label} className="flex flex-col">
                      <div className="mb-1.5 flex items-center justify-between text-xs font-semibold tabular-nums-mono">
                        <span className="text-[#0F172A]">{pct}%</span>
                        {hasGap && sIdx > 0 && (
                          <span className="text-[10px] font-medium text-[#F26522]">
                            -{100 - pct}%
                          </span>
                        )}
                      </div>
                      <div className="flex h-28 items-end gap-1">
                        {Array.from({ length: barCount }, (_, bIdx) => {
                          const maxBarH = Math.max(24, Math.round((pct / 100) * 100));
                          const isPrimaryBar = bIdx === 0;
                          const heightPct = isPrimaryBar
                            ? maxBarH
                            : Math.max(16, Math.round(maxBarH * (0.94 - bIdx * 0.04)));
                          const isColored = isPrimaryBar || bIdx * 2 < activeBars;
                          return (
                            <div
                              key={bIdx}
                              className="flex-1 rounded-sm transition-all"
                              style={{
                                height: `${heightPct}%`,
                                backgroundColor: isPrimaryBar
                                  ? '#004A70'
                                  : isColored
                                  ? '#CBD8E6'
                                  : '#E9EEF4',
                              }}
                            />
                          );
                        })}
                      </div>
                      <div className="mt-2.5 text-[11px] font-medium text-[#475569] truncate">
                        {stage.label}
                      </div>
                      <div className="text-xs font-semibold text-[#0F172A] tabular-nums-mono">
                        {formatViNumber(stage.count)}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>

          {/* Row 3: 3-Card Bottom Insights Grid */}
          <div className="grid grid-cols-1 gap-5 md:grid-cols-2 lg:grid-cols-12">
            {/* Card 1: Semi-circle Radial Gauge (Tỷ lệ sẵn sàng xuất) */}
            <div className="ghn-card p-5 lg:col-span-3 flex flex-col justify-between">
              <div>
                <h2 className="font-display text-base font-semibold text-[#0F172A]">
                  Mức sẵn sàng xuất
                </h2>
                <p className="mt-0.5 text-xs text-[#64748B]">
                  Hồ sơ đủ điều kiện xuất bảng kê
                </p>
              </div>

              <div className="my-4 flex flex-col items-center justify-center">
                <svg viewBox="0 0 180 105" className="w-44 h-auto" aria-hidden="true">
                  <path
                    d="M 16 90 A 74 74 0 0 1 164 90"
                    fill="none"
                    stroke="#E8EDF4"
                    strokeWidth="12"
                    strokeLinecap="round"
                  />
                  <path
                    d="M 16 90 A 74 74 0 0 1 164 90"
                    fill="none"
                    stroke="#004A70"
                    strokeWidth="12"
                    strokeLinecap="round"
                    strokeDasharray={gaugeCircumference}
                    strokeDashoffset={gaugeOffset}
                  />
                  <text
                    x="90"
                    y="74"
                    textAnchor="middle"
                    className="fill-[#0F172A] text-2xl font-bold font-mono"
                  >
                    {analytics.readinessPct}%
                  </text>
                  <text
                    x="90"
                    y="92"
                    textAnchor="middle"
                    className="fill-[#64748B] text-[11px]"
                  >
                    {analytics.readyProfiles}/{analytics.totalProfiles} hồ sơ đạt
                  </text>
                </svg>
              </div>

              <div className="flex items-center justify-between border-t border-[#E5ECF2] pt-3 text-xs">
                <span className="text-[#64748B]">Tổng ô đã kiểm chứng</span>
                <span className="font-mono font-semibold text-[#0F172A] tabular-nums-mono">
                  {formatViNumber(analytics.totalCheckedCells)}
                </span>
              </div>
            </div>

            {/* Card 2: Stacked Proportion Bar (Cấu trúc mẫu BK & Trạng thái) */}
            <div className="ghn-card p-5 lg:col-span-4 flex flex-col justify-between">
              <div>
                <h2 className="font-display text-base font-semibold text-[#0F172A]">
                  Cấu trúc bảng kê (BK)
                </h2>
                <div className="mt-4 grid grid-cols-3 gap-3">
                  <div>
                    <div className="text-[11px] text-[#64748B]">Chi tiết</div>
                    <div className="mt-0.5 text-lg font-bold text-[#0F172A] tabular-nums-mono">
                      {analytics.bkDetailCount}
                    </div>
                  </div>
                  <div>
                    <div className="text-[11px] text-[#64748B]">Kết hợp</div>
                    <div className="mt-0.5 text-lg font-bold text-[#0F172A] tabular-nums-mono">
                      {analytics.bkHybridCount}
                    </div>
                  </div>
                  <div>
                    <div className="text-[11px] text-[#64748B]">Tổng hợp</div>
                    <div className="mt-0.5 text-lg font-bold text-[#0F172A] tabular-nums-mono">
                      {analytics.bkSummaryCount}
                    </div>
                  </div>
                </div>
              </div>

              <div className="my-5">
                <div className="flex h-2.5 w-full overflow-hidden rounded-full bg-[#EEF2F6] gap-0.5">
                  {analytics.bkDetailCount > 0 && (
                    <div
                      className="h-full bg-[#004A70]"
                      style={{
                        width: `${(analytics.bkDetailCount / Math.max(1, analytics.totalProfiles)) * 100}%`,
                      }}
                    />
                  )}
                  {analytics.bkHybridCount > 0 && (
                    <div
                      className="h-full bg-[#0A7EA4]"
                      style={{
                        width: `${(analytics.bkHybridCount / Math.max(1, analytics.totalProfiles)) * 100}%`,
                      }}
                    />
                  )}
                  {analytics.bkSummaryCount > 0 && (
                    <div
                      className="h-full bg-[#0D9488]"
                      style={{
                        width: `${(analytics.bkSummaryCount / Math.max(1, analytics.totalProfiles)) * 100}%`,
                      }}
                    />
                  )}
                </div>
              </div>

              <div className="grid grid-cols-2 gap-x-4 gap-y-2.5 border-t border-[#E5ECF2] pt-3 text-xs">
                <div className="flex items-center justify-between">
                  <span className="flex items-center gap-1.5 text-[#475569]">
                    <span className="h-2 w-2 rounded-full bg-[#004A70]" />
                    Chi tiết chuyến
                  </span>
                  <span className="font-mono font-semibold text-[#0F172A] tabular-nums-mono">
                    {analytics.bkDetailCount}
                  </span>
                </div>
                <div className="flex items-center justify-between">
                  <span className="flex items-center gap-1.5 text-[#475569]">
                    <span className="h-2 w-2 rounded-full bg-[#0A7EA4]" />
                    Kết hợp
                  </span>
                  <span className="font-mono font-semibold text-[#0F172A] tabular-nums-mono">
                    {analytics.bkHybridCount}
                  </span>
                </div>
                <div className="flex items-center justify-between">
                  <span className="flex items-center gap-1.5 text-[#475569]">
                    <span className="h-2 w-2 rounded-full bg-[#0D9488]" />
                    Tổng hợp
                  </span>
                  <span className="font-mono font-semibold text-[#0F172A] tabular-nums-mono">
                    {analytics.bkSummaryCount}
                  </span>
                </div>
                <div className="flex items-center justify-between">
                  <span className="flex items-center gap-1.5 text-[#475569]">
                    <span className="h-2 w-2 rounded-full bg-[#F26522]" />
                    Có cảnh báo
                  </span>
                  <span className="font-mono font-semibold text-[#F26522] tabular-nums-mono">
                    {analytics.profilesWithAlerts}
                  </span>
                </div>
              </div>
            </div>

            {/* Card 3: Compact Customer Table */}
            <div className="ghn-card p-5 md:col-span-2 lg:col-span-5 flex flex-col justify-between">
              <div className="flex items-center justify-between gap-2">
                <h2 className="font-display text-base font-semibold text-[#0F172A]">
                  Chi tiết theo khách hàng
                </h2>
                <span className="text-xs text-[#64748B]">Bấm dòng để tự kiểm tra</span>
              </div>

              <div className="mt-3 overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-[#E5ECF2] text-[#64748B]">
                      <th className="py-2 pr-3 font-medium">Khách hàng</th>
                      <th className="py-2 px-2 text-right font-medium">Dòng</th>
                      <th className="py-2 px-2 text-right font-medium">Cột phí</th>
                      <th className="py-2 px-2 text-right font-medium">Độ khớp</th>
                      <th className="py-2 pl-2 text-right font-medium">Cảnh báo</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#F1F5F9]">
                    {analytics.rows.slice(0, 6).map((row) => (
                      <tr
                        key={row.mkh}
                        onClick={() => onSelectProfileForTest(row.mkh)}
                        className="cursor-pointer transition-colors hover:bg-[#F7F9FB]"
                      >
                        <td className="py-2.5 pr-3">
                          <div className="flex items-center gap-2 min-w-0">
                            <span className="font-mono font-semibold text-[#004A70]">
                              {row.mkh}
                            </span>
                            <span className="truncate max-w-[140px] font-medium text-[#0F172A]">
                              {row.customerName}
                            </span>
                            <ChevronRight className="h-3.5 w-3.5 shrink-0 text-[#94A3B8]" />
                          </div>
                        </td>
                        <td className="whitespace-nowrap py-2.5 px-2 text-right font-mono tabular-nums-mono text-[#334155]">
                          {formatViNumber(row.rowsCount)}
                        </td>
                        <td className="whitespace-nowrap py-2.5 px-2 text-right font-mono tabular-nums-mono text-[#334155]">
                          {row.formulaColsCount}
                        </td>
                        <td className="whitespace-nowrap py-2.5 px-2 text-right font-mono tabular-nums-mono">
                          {row.matchRate === null ? (
                            <span className="text-[#64748B]">—</span>
                          ) : row.matchRate >= 95 ? (
                            <span className="font-semibold text-[#16A34A]">{row.matchRate}%</span>
                          ) : (
                            <span className="font-semibold text-[#F26522]">{row.matchRate}%</span>
                          )}
                        </td>
                        <td className="whitespace-nowrap py-2.5 pl-2 text-right font-mono tabular-nums-mono">
                          {row.warningCount + row.logCount > 0 ? (
                            <span className="inline-flex items-center gap-1 font-semibold text-[#F26522]">
                              {row.warningCount + row.logCount}
                            </span>
                          ) : (
                            <span className="text-[#16A34A]">0</span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          {/* Raw Revenue & Fee Structure Dashboard (session-only) */}
          <OverviewRevenueSection
            profiles={profiles}
            errorLogs={errorLogs}
            selectedMkhFilter={selectedMkhFilter}
            session={overviewRawSession}
            onUpdateSession={onUpdateOverviewRawSession}
            onSelectProfileForTest={onSelectProfileForTest}
            triggerUploadRef={triggerRawUploadRef}
          />
        </>
      )}
    </div>
  );
}

