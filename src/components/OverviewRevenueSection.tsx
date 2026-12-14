import { Fragment, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  BarChart3,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  FileSpreadsheet,
  RotateCcw,
  Search,
  Upload,
  X,
} from 'lucide-react';
import type {
  BatchExportProgress,
  CustomerProfile,
  ErrorLogEntry,
  OverviewCustomerRevenueItem,
  OverviewRawAnalyticsSession,
  SplitRule,
} from '../types/domain';
import {
  extractRawCustomers,
  inspectRawWorkbook,
  runOverviewRevenueAnalysis,
  type RawWorkbookPreview,
} from '../engine/excelExport';
import { formatViNumber } from '../engine/formulaUtils';
import { clearRawSheetCache } from '../engine/rawWorkbookLoader';
import { formatViDateTime } from '../utils/download';

const SERIES_COLORS = [
  '#004A70',
  '#F26522',
  '#0A7EA4',
  '#0D9488',
  '#D97706',
  '#64748B',
] as const;

interface OverviewRevenueSectionProps {
  profiles: CustomerProfile[];
  errorLogs: ErrorLogEntry[];
  selectedMkhFilter: string;
  session: OverviewRawAnalyticsSession | null;
  onUpdateSession: (next: OverviewRawAnalyticsSession | null) => void;
  onSelectProfileForTest: (mkh: string) => void;
  triggerUploadRef: React.MutableRefObject<(() => void) | null>;
}

function normalizeCategoryKey(name: string): string {
  return name.trim().replace(/\s+/g, ' ').toLowerCase();
}

function formatCompactMoney(val: number): string {
  const abs = Math.abs(val);
  const sign = val < 0 ? '-' : '';
  if (abs >= 1_000_000_000) {
    const num = abs / 1_000_000_000;
    return `${sign}${num.toFixed(num >= 10 ? 1 : 2).replace('.', ',')} tỷ`;
  }
  if (abs >= 1_000_000) {
    const num = abs / 1_000_000;
    return `${sign}${num.toFixed(num >= 100 ? 0 : 1).replace('.', ',')} tr`;
  }
  if (abs >= 1_000) {
    return `${sign}${Math.round(abs / 1_000)} k`;
  }
  return formatViNumber(val);
}

function formatCompactCount(val: number): string {
  const abs = Math.abs(val);
  if (abs >= 1_000_000) {
    const num = abs / 1_000_000;
    return `${num.toFixed(num >= 10 ? 1 : 2).replace('.', ',')} tr`;
  }
  if (abs >= 10_000) {
    return `${Math.round(abs / 1_000)} k`;
  }
  return formatViNumber(Math.round(val));
}

function autoDetectMkhAndNameCols(preview: RawWorkbookPreview): {
  mkhCol: number;
  nameCol: number;
} {
  let mkhCol = 0;
  let nameCol = 0;

  for (const cand of preview.headerCandidates) {
    const h = cand.headerName.trim().toLowerCase();
    if (!h || h.startsWith('(cột ')) continue;
    if (
      !mkhCol &&
      (/^(mkh|mã\s*kh|ma\s*kh|mã\s*khách\s*hàng|ma\s*khach\s*hang|customer\s*code|cust\s*code)$/i.test(
        h
      ) ||
        /\b(mkh|mã\s*kh|ma\s*kh|mã\s*khách)\b/i.test(h))
    ) {
      mkhCol = cand.colIndex;
    }
    if (
      !nameCol &&
      (/^(tên\s*kh|ten\s*kh|tên\s*khách\s*hàng|ten\s*khach\s*hang|khách\s*hàng|khach\s*hang|customer\s*name|tên\s*công\s*ty)$/i.test(
        h
      ) ||
        /\b(tên\s*kh|ten\s*kh|tên\s*khách|customer\s*name)\b/i.test(h))
    ) {
      nameCol = cand.colIndex;
    }
  }

  return { mkhCol, nameCol };
}

export function OverviewRevenueSection({
  profiles,
  errorLogs,
  selectedMkhFilter,
  session,
  onUpdateSession,
  onSelectProfileForTest,
  triggerUploadRef,
}: OverviewRevenueSectionProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Pending raw setup state before running calculation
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

  const [loadingPreview, setLoadingPreview] = useState(false);
  const [runningAnalysis, setRunningAnalysis] = useState(false);
  const [progress, setProgress] = useState<BatchExportProgress | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  // Chart & table interactive state
  const [barMode, setBarMode] = useState<'total' | 'stacked'>('total');
  const [hoveredCustomerMkh, setHoveredCustomerMkh] = useState<string | null>(null);
  const [hoveredOrderMkh, setHoveredOrderMkh] = useState<string | null>(null);
  const [hoveredFeeKey, setHoveredFeeKey] = useState<string | null>(null);
  const [expandedRowMkh, setExpandedRowMkh] = useState<string | null>(null);
  const [tableSearch, setTableSearch] = useState('');

  useEffect(() => {
    triggerUploadRef.current = () => {
      fileInputRef.current?.click();
    };
    return () => {
      triggerUploadRef.current = null;
    };
  }, [triggerUploadRef]);

  function clearPendingSetup() {
    clearRawSheetCache();
    setRawBuffer(null);
    setRawPreview(null);
    setErrorMsg(null);
    if (fileInputRef.current) fileInputRef.current.value = '';
  }

  async function handleFileSelected(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoadingPreview(true);
    setErrorMsg(null);

    try {
      await new Promise((r) => setTimeout(r, 20));
      const buf = await file.arrayBuffer();
      const prev = await inspectRawWorkbook(buf, file.name);
      const detected = autoDetectMkhAndNameCols(prev);

      setRawBuffer(buf);
      setRawPreview(prev);
      setRawSheet(prev.selectedSheet);
      setHeaderRow(prev.detectedHeaderRow);
      setDataStartRow(prev.detectedDataStartRow);
      setIsCombinedCol(false);
      setMkhColIndex(detected.mkhCol);
      setNameColIndex(detected.nameCol);
    } catch (err) {
      setErrorMsg(
        err instanceof Error
          ? err.message
          : 'Không thể đọc file dữ liệu thô (.xlsx, .xlsb, .csv).'
      );
    } finally {
      setLoadingPreview(false);
    }
  }

  async function refreshPreview(nextSheet: string, nextHeader: number, nextStart: number) {
    if (!rawBuffer || !rawPreview) return;
    const safeH = Math.max(1, nextHeader);
    const safeS = Math.max(safeH + 1, nextStart);
    setRawSheet(nextSheet);
    setHeaderRow(safeH);
    setDataStartRow(safeS);
    setErrorMsg(null);

    try {
      const prev = await inspectRawWorkbook(
        rawBuffer,
        rawPreview.fileName,
        nextSheet,
        safeH,
        safeS
      );
      const detected = autoDetectMkhAndNameCols(prev);
      setRawPreview(prev);
      setMkhColIndex(detected.mkhCol);
      setNameColIndex(detected.nameCol);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Lỗi đọc lại preview file raw.');
    }
  }

  async function handleRunOverviewCalculation() {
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

    setRunningAnalysis(true);
    setProgress(null);

    try {
      await new Promise((r) => setTimeout(r, 20));
      const extractRes = await extractRawCustomers(
        rawBuffer,
        rawSheet,
        dataStartRow,
        mkhColIndex,
        isCombinedCol ? mkhColIndex : nameColIndex,
        splitRule,
        rawPreview.fileName
      );
      if (extractRes.customers.length === 0) {
        throw new Error('Không tìm thấy dòng nào có Mã khách hàng (MKH) trong file raw.');
      }

      const rawHeaders = rawPreview.headerCandidates.map((h) =>
        h.headerName.startsWith('(Cột ') ? '' : h.headerName
      );

      const analyticsSession = await runOverviewRevenueAnalysis({
        profiles,
        rawCustomers: extractRes.customers,
        rawHeaders,
        rawBuffer,
        rawFileName: rawPreview.fileName,
        rawSheetName: rawSheet,
        errorLogs,
        onProgress: (p) => setProgress(p),
      });

      onUpdateSession(analyticsSession);
      setHoveredCustomerMkh(null);
      setHoveredOrderMkh(null);
      setHoveredFeeKey(null);
      setExpandedRowMkh(null);
      setTableSearch('');
      clearPendingSetup();
    } catch (err) {
      setErrorMsg(
        err instanceof Error
          ? err.message
          : 'Không thể chạy phân tích doanh thu từ file raw.'
      );
    } finally {
      setRunningAnalysis(false);
      setProgress(null);
    }
  }

  // Filter session items by top-page MKH selector
  const scopedItems = useMemo(() => {
    if (!session) return [];
    if (selectedMkhFilter === 'ALL') return session.customerItems;
    return session.customerItems.filter(
      (item) => item.mkh.trim().toLowerCase() === selectedMkhFilter.trim().toLowerCase()
    );
  }, [session, selectedMkhFilter]);

  const financialSummary = useMemo(() => {
    const totalRevenue = scopedItems.reduce(
      (acc, i) => acc + (i.bkTotalFreight ?? i.revenue ?? 0),
      0
    );
    const totalOrders = scopedItems.reduce((acc, i) => acc + (i.bkTotalOrders ?? 0), 0);
    const totalFreightFee = scopedItems.reduce((acc, i) => acc + (i.bkFreightFee ?? 0), 0);
    const totalVatFee = scopedItems.reduce((acc, i) => acc + (i.bkVatFee ?? 0), 0);
    const totalComponentFees = scopedItems.reduce((acc, i) => acc + i.componentFeeTotal, 0);
    const totalRows = scopedItems.reduce((acc, i) => acc + i.rowCount, 0);
    const totalErrorCells = scopedItems.reduce((acc, i) => acc + i.errorCellCount, 0);
    const cleanCustomers = scopedItems.filter(
      (i) => !i.fatalError && i.errorCellCount === 0
    ).length;
    const matchedTotalFreightCount = scopedItems.filter(
      (i) => i.bkTotalFreight !== null
    ).length;
    const matchedTotalOrdersCount = scopedItems.filter(
      (i) => i.bkTotalOrders !== null
    ).length;
    const matchedFreightAndVatCount = scopedItems.filter(
      (i) => i.bkFreightFee !== null || i.bkVatFee !== null
    ).length;
    const missingBkLabelsCount = scopedItems.filter(
      (i) => !i.fatalError && (i.bkTotalFreight === null || i.bkTotalOrders === null)
    ).length;

    const categoryMap = new Map<
      string,
      { key: string; label: string; sum: number; customerCount: number }
    >();

    for (const item of scopedItems) {
      const seenInCustomer = new Set<string>();
      for (const cf of item.componentFees) {
        if (cf.numericSum <= 0) continue;
        const key = normalizeCategoryKey(cf.headerName);
        if (!key) continue;
        const existing = categoryMap.get(key);
        if (existing) {
          existing.sum += cf.numericSum;
          if (!seenInCustomer.has(key)) {
            existing.customerCount += 1;
            seenInCustomer.add(key);
          }
        } else {
          categoryMap.set(key, {
            key,
            label: cf.headerName.trim().replace(/\s+/g, ' '),
            sum: cf.numericSum,
            customerCount: 1,
          });
          seenInCustomer.add(key);
        }
      }
    }

    const sortedCategories = Array.from(categoryMap.values()).sort((a, b) => b.sum - a.sum);
    const topFive = sortedCategories.slice(0, 5);
    const otherCategories = sortedCategories.slice(5);
    const otherSum = otherCategories.reduce((acc, c) => acc + c.sum, 0);

    const legendCategories = [
      ...topFive.map((c, idx) => ({
        key: c.key,
        label: c.label,
        sum: c.sum,
        customerCount: c.customerCount,
        color: SERIES_COLORS[idx],
      })),
      ...(otherSum > 0
        ? [
            {
              key: '__other__',
              label: `Phí khác (${otherCategories.length} loại)`,
              sum: otherSum,
              customerCount: scopedItems.length,
              color: SERIES_COLORS[5],
            },
          ]
        : []),
    ];

    const totalCategorizedFeeSum = legendCategories.reduce((acc, c) => acc + c.sum, 0);

    return {
      totalRevenue,
      totalOrders,
      totalFreightFee,
      totalVatFee,
      totalComponentFees,
      totalRows,
      totalErrorCells,
      cleanCustomers,
      matchedTotalFreightCount,
      matchedTotalOrdersCount,
      matchedFreightAndVatCount,
      missingBkLabelsCount,
      uniqueFeeCategoriesCount: sortedCategories.length,
      legendCategories,
      topKeysSet: new Set(topFive.map((c) => c.key)),
      totalCategorizedFeeSum,
    };
  }, [scopedItems]);

  // Top 12 customers for Revenue SVG Column Chart (sorted by Tổng Cước BK descending)
  const barChartCustomers = useMemo(() => {
    const sorted = [...scopedItems].sort((a, b) => b.revenue - a.revenue);
    const top = sorted.slice(0, 12);
    return top.map((item) => {
      const segmentTotals = new Map<string, number>();
      let otherTotal = 0;

      for (const cf of item.componentFees) {
        if (cf.numericSum <= 0) continue;
        const key = normalizeCategoryKey(cf.headerName);
        if (financialSummary.topKeysSet.has(key)) {
          segmentTotals.set(key, (segmentTotals.get(key) ?? 0) + cf.numericSum);
        } else {
          otherTotal += cf.numericSum;
        }
      }
      if (otherTotal > 0) {
        segmentTotals.set('__other__', otherTotal);
      }

      const stackedTotal = Array.from(segmentTotals.values()).reduce((a, b) => a + b, 0);
      return {
        item,
        segmentTotals,
        stackedTotal: stackedTotal > 0 ? stackedTotal : Math.max(0, item.revenue),
      };
    });
  }, [scopedItems, financialSummary.topKeysSet]);

  const barChartGeometry = useMemo(() => {
    const W = 580;
    const H = 235;
    const padL = 56;
    const padR = 14;
    const padT = 18;
    const padB = 34;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;

    const maxVal = Math.max(
      1000,
      ...barChartCustomers.map((c) =>
        barMode === 'stacked' ? c.stackedTotal : Math.max(0, c.item.revenue)
      )
    );

    const n = Math.max(1, barChartCustomers.length);
    const slotW = plotW / n;
    const barW = Math.min(36, Math.max(14, slotW * 0.56));

    const bars = barChartCustomers.map((entry, idx) => {
      const x = padL + idx * slotW + (slotW - barW) / 2;
      const totalVal =
        barMode === 'stacked' ? entry.stackedTotal : Math.max(0, entry.item.revenue);
      const totalH = maxVal > 0 ? (totalVal / maxVal) * plotH : 0;

      // Build stacked segments from bottom up
      const segments: { key: string; label: string; value: number; y: number; h: number; color: string }[] = [];
      if (barMode === 'stacked') {
        let cursorY = padT + plotH;
        for (const cat of financialSummary.legendCategories) {
          const val = entry.segmentTotals.get(cat.key) ?? 0;
          if (val <= 0) continue;
          const h = (val / maxVal) * plotH;
          cursorY -= h;
          segments.push({
            key: cat.key,
            label: cat.label,
            value: val,
            y: cursorY,
            h,
            color: cat.color,
          });
        }
      }

      return {
        entry,
        x,
        barW,
        yTop: padT + plotH - totalH,
        totalH,
        segments,
      };
    });

    return { W, H, padL, padR, padT, padB, plotW, plotH, maxVal, bars };
  }, [barChartCustomers, barMode, financialSummary.legendCategories]);

  const activeCustomerEntry = useMemo(() => {
    if (barChartCustomers.length === 0) return null;
    if (hoveredCustomerMkh) {
      const found = barChartCustomers.find((b) => b.item.mkh === hoveredCustomerMkh);
      if (found) return found;
    }
    return barChartCustomers[0];
  }, [barChartCustomers, hoveredCustomerMkh]);

  // Top 12 customers for Ranked Tổng Đơn (BK) SVG Column Chart
  const orderChartCustomers = useMemo(() => {
    return [...scopedItems]
      .sort((a, b) => (b.bkTotalOrders ?? 0) - (a.bkTotalOrders ?? 0))
      .slice(0, 12);
  }, [scopedItems]);

  const orderChartGeometry = useMemo(() => {
    const W = 580;
    const H = 235;
    const padL = 48;
    const padR = 14;
    const padT = 18;
    const padB = 34;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;

    const rawMax = Math.max(4, ...orderChartCustomers.map((c) => Math.max(0, c.bkTotalOrders ?? 0)));
    // Round maxVal cleanly to multiple of 4 so Y-axis ticks stay whole numbers
    const maxVal = Math.ceil(rawMax / 4) * 4;

    const n = Math.max(1, orderChartCustomers.length);
    const slotW = plotW / n;
    const barW = Math.min(36, Math.max(14, slotW * 0.56));

    const bars = orderChartCustomers.map((item, idx) => {
      const x = padL + idx * slotW + (slotW - barW) / 2;
      const val = Math.max(0, item.bkTotalOrders ?? 0);
      const totalH = maxVal > 0 ? (val / maxVal) * plotH : 0;
      return {
        item,
        x,
        barW,
        val,
        yTop: padT + plotH - totalH,
        totalH,
      };
    });

    return { W, H, padL, padR, padT, padB, plotW, plotH, maxVal, bars };
  }, [orderChartCustomers]);

  const activeOrderCustomer = useMemo(() => {
    if (orderChartCustomers.length === 0) return null;
    if (hoveredOrderMkh) {
      const found = orderChartCustomers.find((c) => c.mkh === hoveredOrderMkh);
      if (found) return found;
    }
    return orderChartCustomers[0];
  }, [orderChartCustomers, hoveredOrderMkh]);

  // Donut Chart geometry
  const donutSegments = useMemo(() => {
    const total = financialSummary.totalCategorizedFeeSum;
    if (total <= 0) return [];
    const r = 64;
    const circumference = 2 * Math.PI * r;
    let accumulatedPct = 0;

    return financialSummary.legendCategories.map((cat) => {
      const pct = cat.sum / total;
      const dashLen = pct * circumference;
      const offset = -accumulatedPct * circumference;
      accumulatedPct += pct;
      return {
        ...cat,
        pct: Math.round(pct * 1000) / 10,
        dashArray: `${dashLen.toFixed(2)} ${(circumference - dashLen).toFixed(2)}`,
        dashOffset: offset.toFixed(2),
      };
    });
  }, [financialSummary]);

  const filteredTableItems = useMemo(() => {
    const q = tableSearch.trim().toLowerCase();
    if (!q) return scopedItems;
    return scopedItems.filter(
      (i) =>
        i.mkh.toLowerCase().includes(q) ||
        i.customerName.toLowerCase().includes(q)
    );
  }, [scopedItems, tableSearch]);

  if (profiles.length === 0) {
    return null;
  }

  return (
    <section className="space-y-5 pt-2">
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xlsb,.csv,text/csv,application/vnd.ms-excel.sheet.binary.macroEnabled.12,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        onChange={handleFileSelected}
        className="hidden"
      />

      {/* Section Header */}
      <div className="flex flex-wrap items-center justify-between gap-3 border-t border-[#E5ECF2] pt-6">
        <div>
          <h2 className="font-display text-lg font-bold tracking-tight text-[#004A70]">
            Phân tích doanh thu &amp; cơ cấu phí từ file raw
          </h2>
          {session ? (
            <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-[#64748B]">
              <span>
                Tệp: <strong className="font-mono text-[#0F172A]">{session.fileName}</strong>
              </span>
              <span aria-hidden="true">·</span>
              <span>Sheet {session.sheetName}</span>
              <span aria-hidden="true">·</span>
              <span className="tabular-nums-mono">
                {session.matchedCustomersCount} khách đã học ({formatViNumber(session.totalRawRows)} dòng)
              </span>
              {session.unlearnedCustomersCount > 0 && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-[#F26522] font-medium tabular-nums-mono">
                    {session.unlearnedCustomersCount} khách mới chưa học
                  </span>
                </>
              )}
              <span aria-hidden="true">·</span>
              <span>Chạy lúc {formatViDateTime(session.computedAt)}</span>
            </div>
          ) : (
            <p className="mt-1 text-xs text-[#64748B]">
              Nạp nhanh file raw hàng tháng (.xlsx, .xlsb, .csv) để chạy công thức từng khách hàng đã học và xem biểu đồ doanh thu, tỷ trọng phí trong phiên hiện tại.
            </p>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            disabled={loadingPreview || runningAnalysis}
            className="inline-flex min-h-[38px] items-center gap-2 rounded-xl border border-[#004A70] bg-white px-3.5 py-1.5 text-xs font-semibold text-[#004A70] hover:bg-[#EDF4F8] disabled:opacity-50 transition-colors whitespace-nowrap shrink-0"
          >
            <Upload className="h-3.5 w-3.5" />
            {loadingPreview
              ? 'Đang đọc file...'
              : session
              ? 'Import raw khác'
              : 'Import Raw tính doanh thu'}
          </button>

          {session && !rawPreview && (
            <button
              type="button"
              onClick={() => onUpdateSession(null)}
              className="inline-flex min-h-[38px] items-center gap-1.5 rounded-xl border border-[#E5ECF2] bg-white px-3 py-1.5 text-xs font-medium text-[#64748B] hover:text-[#0F172A] hover:bg-[#F7F9FB] transition-colors whitespace-nowrap shrink-0"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              Xóa phiên raw
            </button>
          )}
        </div>
      </div>

      {errorMsg && (
        <div className="flex items-start gap-2.5 rounded-2xl border border-red-200 bg-red-50 p-4 text-sm text-red-900">
          <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#DC2626]" />
          <span>{errorMsg}</span>
        </div>
      )}

      {/* Column Confirmation & Calculation Setup Panel (shown right after picking a raw file) */}
      {rawPreview && (
        <div className="ghn-card p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-[#E5ECF2] pb-3.5">
            <div>
              <h3 className="font-display text-base font-semibold text-[#0F172A]">
                Xác nhận cột MKH &amp; Tên khách hàng để chạy công thức doanh thu
              </h3>
              <p className="mt-0.5 text-xs text-[#64748B]">
                Tệp: <span className="font-mono text-[#0F172A]">{rawPreview.fileName}</span> ·{' '}
                <span className="tabular-nums-mono">
                  ~{formatViNumber(rawPreview.estimatedTotalRows)} dòng
                </span>
              </p>
            </div>
            <button
              type="button"
              onClick={clearPendingSetup}
              disabled={runningAnalysis}
              className="inline-flex h-8 w-8 items-center justify-center rounded-lg border border-[#E5ECF2] text-[#64748B] hover:text-[#0F172A] hover:bg-[#F7F9FB]"
              aria-label="Hủy import file raw"
            >
              <X className="h-4 w-4" />
            </button>
          </div>

          <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
            <div>
              <label className="block text-xs font-medium text-[#475569]">Sheet dữ liệu raw</label>
              <select
                value={rawSheet}
                disabled={runningAnalysis}
                onChange={(e) => refreshPreview(e.target.value, headerRow, dataStartRow)}
                className="ghn-input mt-1.5 min-h-[40px] w-full px-3 py-2 text-sm"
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
                disabled={runningAnalysis}
                onChange={(e) => {
                  const h = parseInt(e.target.value, 10) || 1;
                  refreshPreview(rawSheet, h, Math.max(h + 1, dataStartRow));
                }}
                className="ghn-input mt-1.5 min-h-[40px] w-full px-3 py-2 text-sm font-mono"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-[#475569]">Dòng dữ liệu đầu tiên</label>
              <input
                type="number"
                min={headerRow + 1}
                max={220}
                value={dataStartRow}
                disabled={runningAnalysis}
                onChange={(e) => {
                  const s = parseInt(e.target.value, 10) || headerRow + 1;
                  refreshPreview(rawSheet, headerRow, s);
                }}
                className="ghn-input mt-1.5 min-h-[40px] w-full px-3 py-2 text-sm font-mono"
              />
            </div>
          </div>

          <div className="space-y-3">
            <label className="inline-flex items-center gap-2 text-xs font-medium text-[#0F172A]">
              <input
                type="checkbox"
                checked={isCombinedCol}
                disabled={runningAnalysis}
                onChange={(e) => setIsCombinedCol(e.target.checked)}
                className="h-4 w-4 accent-[#004A70]"
              />
              MKH và Tên khách hàng nằm chung trong 1 cột
            </label>

            <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
              <div>
                <label className="block text-xs font-medium text-[#475569]">
                  {isCombinedCol ? 'Cột chứa chung MKH + Tên' : 'Cột Mã khách hàng (MKH)'}{' '}
                  <span className="text-[#F26522]">*</span>
                </label>
                <select
                  value={mkhColIndex}
                  disabled={runningAnalysis}
                  onChange={(e) => setMkhColIndex(Number(e.target.value))}
                  className="ghn-input mt-1.5 min-h-[40px] w-full px-3 py-2 text-sm"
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
                    Cột Tên khách hàng <span className="text-[#F26522]">*</span>
                  </label>
                  <select
                    value={nameColIndex}
                    disabled={runningAnalysis}
                    onChange={(e) => setNameColIndex(Number(e.target.value))}
                    className="ghn-input mt-1.5 min-h-[40px] w-full px-3 py-2 text-sm"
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
                      disabled={runningAnalysis}
                      onChange={(e) => setDelimiter(e.target.value)}
                      className="ghn-input mt-1.5 min-h-[40px] w-full px-3 py-2 text-sm font-mono"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-[#475569]">Vị trí MKH</label>
                    <select
                      value={mkhPosition}
                      disabled={runningAnalysis}
                      onChange={(e) => setMkhPosition(e.target.value as 'first' | 'second')}
                      className="ghn-input mt-1.5 min-h-[40px] w-full px-3 py-2 text-sm"
                    >
                      <option value="first">MKH đứng trước</option>
                      <option value="second">MKH đứng sau</option>
                    </select>
                  </div>
                </div>
              )}
            </div>
          </div>

          {runningAnalysis && progress && (
            <div className="space-y-2 border-t border-[#E5ECF2] pt-3">
              <div className="flex items-center justify-between gap-2 text-xs">
                <span className="font-medium text-[#0F172A]">
                  Đang chạy công thức{' '}
                  <span className="font-mono font-semibold text-[#004A70]">{progress.mkh}</span> —{' '}
                  {progress.customerName}
                </span>
                <span className="font-mono text-[#64748B] tabular-nums-mono">
                  {progress.current} / {progress.total}
                </span>
              </div>
              <div className="h-2 w-full overflow-hidden rounded-full bg-[#EEF2F6]">
                <div
                  className="h-full rounded-full bg-[#004A70] transition-all duration-150"
                  style={{
                    width: `${
                      progress.total > 0
                        ? Math.round((progress.current / progress.total) * 100)
                        : 0
                    }%`,
                  }}
                />
              </div>
            </div>
          )}

          <div className="flex flex-wrap items-center justify-end gap-3 pt-1">
            <button
              type="button"
              onClick={clearPendingSetup}
              disabled={runningAnalysis}
              className="min-h-[40px] rounded-xl border border-[#E5ECF2] bg-white px-4 py-2 text-xs font-medium text-[#475569] hover:bg-[#F7F9FB] disabled:opacity-50"
            >
              Hủy
            </button>
            <button
              type="button"
              onClick={handleRunOverviewCalculation}
              disabled={runningAnalysis}
              className="inline-flex min-h-[40px] items-center gap-2 rounded-xl bg-[#004A70] px-5 py-2 text-sm font-medium text-white hover:bg-[#003856] disabled:opacity-50 transition-colors"
            >
              <BarChart3 className="h-4 w-4" />
              {runningAnalysis ? 'Đang tính toán doanh thu...' : 'Tính doanh thu & vẽ Dashboard'}
            </button>
          </div>
        </div>
      )}

      {/* Empty State before raw import */}
      {!session && !rawPreview && (
        <div className="ghn-card border-dashed border-[#CBD5E1] p-7 text-center">
          <div className="mx-auto flex h-11 w-11 items-center justify-center rounded-2xl bg-[#EDF4F8] text-[#004A70]">
            <FileSpreadsheet className="h-5 w-5" />
          </div>
          <h3 className="mt-3 font-display text-sm font-semibold text-[#0F172A]">
            Chưa nạp file raw để phân tích doanh thu
          </h3>
          <p className="mx-auto mt-1 max-w-lg text-xs leading-relaxed text-[#64748B]">
            Khi tải lên file dữ liệu thô, hệ thống sẽ tự khớp và chạy công thức của {profiles.length} hồ sơ đã học để tổng hợp doanh thu và cơ cấu các loại phí trên Dashboard.
          </p>
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            disabled={loadingPreview}
            className="mt-4 inline-flex min-h-[40px] items-center gap-2 rounded-xl bg-[#004A70] px-4 py-2 text-xs font-semibold text-white hover:bg-[#003856] disabled:opacity-50 transition-colors"
          >
            <Upload className="h-3.5 w-3.5" />
            Chọn file raw (.xlsx, .xlsb, .csv)
          </button>
        </div>
      )}

      {/* Populated Financial Revenue & Fee Dashboard */}
      {session && (
        <div className="space-y-5">
          {scopedItems.length === 0 ? (
            <div className="ghn-card p-6 text-center text-sm text-[#64748B]">
              Khách hàng đang lọc không có dòng phát sinh nào trong file raw{' '}
              <span className="font-mono text-[#0F172A]">{session.fileName}</span>.
            </div>
          ) : (
            <>
              {/* 4 Financial KPI Cards */}
              <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
                <div className="ghn-card p-4 sm:p-5 flex flex-col justify-between">
                  <div className="text-xs font-medium text-[#64748B]">
                    Tổng doanh thu (Tổng Cước BK)
                  </div>
                  <div className="mt-2.5 text-2xl font-bold tracking-tight text-[#004A70] font-mono tabular-nums-mono">
                    {formatViNumber(Math.round(financialSummary.totalRevenue))} đ
                  </div>
                  <p className="mt-2 text-xs text-[#64748B] tabular-nums-mono">
                    Khớp {financialSummary.matchedTotalFreightCount}/{scopedItems.length} khách có nhãn Tổng Cước trên BK
                  </p>
                </div>

                <div className="ghn-card p-4 sm:p-5 flex flex-col justify-between">
                  <div className="text-xs font-medium text-[#64748B]">Tổng Đơn hàng (BK)</div>
                  <div className="mt-2.5 text-2xl font-bold tracking-tight text-[#0A7EA4] font-mono tabular-nums-mono">
                    {formatViNumber(Math.round(financialSummary.totalOrders))} đơn
                  </div>
                  <p className="mt-2 text-xs text-[#64748B] tabular-nums-mono">
                    TB{' '}
                    {financialSummary.totalOrders > 0
                      ? formatViNumber(
                          Math.round(financialSummary.totalRevenue / financialSummary.totalOrders)
                        )
                      : 0}{' '}
                    đ/đơn · {formatViNumber(financialSummary.totalRows)} dòng raw
                  </p>
                </div>

                <div className="ghn-card p-4 sm:p-5 flex flex-col justify-between">
                  <div className="text-xs font-medium text-[#64748B]">Cước &amp; VAT (Sheet BK)</div>
                  <div className="mt-2.5 text-2xl font-bold tracking-tight text-[#0F172A] font-mono tabular-nums-mono">
                    {formatViNumber(Math.round(financialSummary.totalFreightFee))} đ
                  </div>
                  <p className="mt-2 text-xs text-[#64748B] tabular-nums-mono">
                    VAT:{' '}
                    <strong className="font-semibold text-[#F26522]">
                      {formatViNumber(Math.round(financialSummary.totalVatFee))} đ
                    </strong>
                    {financialSummary.totalFreightFee > 0
                      ? ` (${((financialSummary.totalVatFee / financialSummary.totalFreightFee) * 100).toFixed(1)}%)`
                      : ''}
                  </p>
                </div>

                <div className="ghn-card p-4 sm:p-5 flex flex-col justify-between">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-xs font-medium text-[#64748B]">Độ sạch công thức raw</span>
                    {financialSummary.totalErrorCells === 0 &&
                    financialSummary.missingBkLabelsCount === 0 ? (
                      <CheckCircle2 className="h-4 w-4 text-[#16A34A]" />
                    ) : (
                      <AlertTriangle className="h-4 w-4 text-[#F26522]" />
                    )}
                  </div>
                  <div className="mt-2.5 text-2xl font-bold tracking-tight text-[#0F172A] font-mono tabular-nums-mono">
                    {financialSummary.cleanCustomers}/{scopedItems.length} khách
                  </div>
                  <p
                    className={`mt-2 text-xs tabular-nums-mono ${
                      financialSummary.totalErrorCells > 0 ||
                      financialSummary.missingBkLabelsCount > 0
                        ? 'text-[#F26522] font-medium'
                        : 'text-[#64748B]'
                    }`}
                  >
                    {financialSummary.totalErrorCells > 0
                      ? `${formatViNumber(financialSummary.totalErrorCells)} ô lỗi (#N/A, #REF!, ...)`
                      : financialSummary.missingBkLabelsCount > 0
                      ? `${financialSummary.missingBkLabelsCount} khách chưa khớp đủ nhãn BK`
                      : 'Không phát hiện ô lỗi công thức'}
                  </p>
                </div>
              </div>

              {/* Row 1 Charts: Doanh thu (Tổng Cước BK) + Thống kê Tổng Đơn (BK) */}
              <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
                {/* Left Chart: Customer Revenue Bar / Stacked Fee Chart */}
                <div className="ghn-card p-5 lg:col-span-6 flex flex-col justify-between">
                  <div className="flex flex-wrap items-start justify-between gap-3">
                    <div>
                      <h3 className="font-display text-base font-semibold text-[#0F172A]">
                        Doanh thu theo khách hàng (Tổng Cước BK)
                      </h3>
                      <p className="mt-0.5 text-xs text-[#64748B]">
                        {scopedItems.length > 12
                          ? `Top 12/${scopedItems.length} khách hàng có Tổng Cước cao nhất`
                          : `Xếp hạng ${scopedItems.length} khách hàng theo Tổng Cước trên BK`}
                      </p>
                    </div>

                    <div className="inline-flex items-center gap-1 rounded-xl bg-[#EDF4F8] p-1 text-xs font-medium">
                      <button
                        type="button"
                        onClick={() => setBarMode('total')}
                        className={`rounded-lg px-2.5 py-1 transition-colors whitespace-nowrap shrink-0 ${
                          barMode === 'total'
                            ? 'bg-white text-[#004A70] shadow-xs font-semibold'
                            : 'text-[#64748B] hover:text-[#0F172A]'
                        }`}
                      >
                        Tổng Cước BK
                      </button>
                      <button
                        type="button"
                        onClick={() => setBarMode('stacked')}
                        className={`rounded-lg px-2.5 py-1 transition-colors whitespace-nowrap shrink-0 ${
                          barMode === 'stacked'
                            ? 'bg-white text-[#004A70] shadow-xs font-semibold'
                            : 'text-[#64748B] hover:text-[#0F172A]'
                        }`}
                      >
                        Xếp chồng phí AP+
                      </button>
                    </div>
                  </div>

                  <div className="mt-4">
                    <svg
                      viewBox={`0 0 ${barChartGeometry.W} ${barChartGeometry.H}`}
                      className="w-full h-auto overflow-visible select-none"
                      role="img"
                      aria-label="Biểu đồ doanh thu Tổng Cước BK theo từng khách hàng"
                    >
                      {[0, 0.25, 0.5, 0.75, 1].map((t, idx) => {
                        const y = barChartGeometry.padT + barChartGeometry.plotH * (1 - t);
                        const val = barChartGeometry.maxVal * t;
                        return (
                          <g key={idx}>
                            <line
                              x1={barChartGeometry.padL}
                              y1={y}
                              x2={barChartGeometry.W - barChartGeometry.padR}
                              y2={y}
                              stroke="#EEF2F6"
                              strokeDasharray="3 3"
                              strokeWidth="1"
                            />
                            <text
                              x={barChartGeometry.padL - 8}
                              y={y + 3}
                              textAnchor="end"
                              className="fill-[#94A3B8] text-[10px] font-mono"
                            >
                              {formatCompactMoney(val)}
                            </text>
                          </g>
                        );
                      })}

                      {barChartGeometry.bars.map((b) => {
                        const mkh = b.entry.item.mkh;
                        const isActive = activeCustomerEntry?.item.mkh === mkh;
                        return (
                          <g
                            key={mkh}
                            className="cursor-pointer"
                            onMouseEnter={() => {
                              setHoveredCustomerMkh(mkh);
                              setHoveredOrderMkh(mkh);
                            }}
                            onClick={() => {
                              setHoveredCustomerMkh(mkh);
                              setHoveredOrderMkh(mkh);
                              setExpandedRowMkh((prev) => (prev === mkh ? null : mkh));
                            }}
                          >
                            <rect
                              x={b.x - 4}
                              y={barChartGeometry.padT}
                              width={b.barW + 8}
                              height={barChartGeometry.plotH + 28}
                              fill={isActive ? '#EDF4F8' : 'transparent'}
                              opacity={isActive ? 0.55 : 0}
                              rx="4"
                            />

                            {barMode === 'total' ? (
                              <rect
                                x={b.x}
                                y={b.yTop}
                                width={b.barW}
                                height={Math.max(2, b.totalH)}
                                rx="3"
                                fill={isActive ? '#F26522' : '#004A70'}
                              />
                            ) : (
                              b.segments.map((seg) => (
                                <rect
                                  key={seg.key}
                                  x={b.x}
                                  y={seg.y}
                                  width={b.barW}
                                  height={Math.max(1, seg.h)}
                                  fill={seg.color}
                                  opacity={
                                    hoveredFeeKey && hoveredFeeKey !== seg.key ? 0.35 : 1
                                  }
                                />
                              ))
                            )}

                            <text
                              x={b.x + b.barW / 2}
                              y={barChartGeometry.H - 8}
                              textAnchor="middle"
                              className={`text-[10px] font-mono ${
                                isActive ? 'fill-[#004A70] font-semibold' : 'fill-[#64748B]'
                              }`}
                            >
                              {mkh.length > 7 ? `${mkh.slice(0, 6)}…` : mkh}
                            </text>
                          </g>
                        );
                      })}
                    </svg>

                    {activeCustomerEntry && (
                      <div className="mt-3 flex flex-wrap items-center justify-between gap-2 rounded-xl border border-[#E5ECF2] bg-[#F7F9FB] px-3.5 py-2.5 text-xs">
                        <div className="flex items-center gap-2 min-w-0">
                          <span className="font-mono font-semibold text-[#004A70]">
                            {activeCustomerEntry.item.mkh}
                          </span>
                          <span className="truncate font-medium text-[#0F172A]">
                            {activeCustomerEntry.item.customerName}
                          </span>
                        </div>
                        <div className="flex flex-wrap items-center gap-3 tabular-nums-mono text-[#475569]">
                          <span>
                            Cước:{' '}
                            <strong className="text-[#0F172A] font-mono">
                              {activeCustomerEntry.item.bkFreightFee !== null
                                ? `${formatViNumber(Math.round(activeCustomerEntry.item.bkFreightFee))} đ`
                                : '—'}
                            </strong>
                          </span>
                          <span>
                            VAT:{' '}
                            <strong className="text-[#0F172A] font-mono">
                              {activeCustomerEntry.item.bkVatFee !== null
                                ? `${formatViNumber(Math.round(activeCustomerEntry.item.bkVatFee))} đ`
                                : '—'}
                            </strong>
                          </span>
                          <span>
                            Tổng Cước:{' '}
                            <strong className="text-[#004A70] font-mono">
                              {formatViNumber(Math.round(activeCustomerEntry.item.revenue))} đ
                            </strong>
                          </span>
                        </div>
                      </div>
                    )}
                  </div>
                </div>

                {/* Right Chart: Ranked Tổng Đơn (BK) per Customer */}
                <div className="ghn-card p-5 lg:col-span-6 flex flex-col justify-between">
                  <div>
                    <h3 className="font-display text-base font-semibold text-[#0F172A]">
                      Thống kê Tổng Đơn theo khách hàng (BK)
                    </h3>
                    <p className="mt-0.5 text-xs text-[#64748B]">
                      {scopedItems.length > 12
                        ? `Top 12/${scopedItems.length} khách hàng xếp hạng theo Tổng Đơn trên sheet BK`
                        : `Xếp hạng ${scopedItems.length} khách hàng theo Tổng Đơn trên sheet BK`}
                    </p>
                  </div>

                  <div className="mt-4">
                    <svg
                      viewBox={`0 0 ${orderChartGeometry.W} ${orderChartGeometry.H}`}
                      className="w-full h-auto overflow-visible select-none"
                      role="img"
                      aria-label="Biểu đồ cột xếp hạng Tổng Đơn BK theo từng khách hàng"
                    >
                      {[0, 0.25, 0.5, 0.75, 1].map((t, idx) => {
                        const y = orderChartGeometry.padT + orderChartGeometry.plotH * (1 - t);
                        const val = orderChartGeometry.maxVal * t;
                        return (
                          <g key={idx}>
                            <line
                              x1={orderChartGeometry.padL}
                              y1={y}
                              x2={orderChartGeometry.W - orderChartGeometry.padR}
                              y2={y}
                              stroke="#EEF2F6"
                              strokeDasharray="3 3"
                              strokeWidth="1"
                            />
                            <text
                              x={orderChartGeometry.padL - 8}
                              y={y + 3}
                              textAnchor="end"
                              className="fill-[#94A3B8] text-[10px] font-mono"
                            >
                              {formatCompactCount(val)}
                            </text>
                          </g>
                        );
                      })}

                      {orderChartGeometry.bars.map((b) => {
                        const mkh = b.item.mkh;
                        const isActive = activeOrderCustomer?.mkh === mkh;
                        return (
                          <g
                            key={mkh}
                            className="cursor-pointer"
                            onMouseEnter={() => {
                              setHoveredOrderMkh(mkh);
                              setHoveredCustomerMkh(mkh);
                            }}
                            onClick={() => {
                              setHoveredOrderMkh(mkh);
                              setHoveredCustomerMkh(mkh);
                              setExpandedRowMkh((prev) => (prev === mkh ? null : mkh));
                            }}
                          >
                            <rect
                              x={b.x - 4}
                              y={orderChartGeometry.padT}
                              width={b.barW + 8}
                              height={orderChartGeometry.plotH + 28}
                              fill={isActive ? '#EDF4F8' : 'transparent'}
                              opacity={isActive ? 0.55 : 0}
                              rx="4"
                            />

                            <rect
                              x={b.x}
                              y={b.yTop}
                              width={b.barW}
                              height={Math.max(2, b.totalH)}
                              rx="3"
                              fill={isActive ? '#F26522' : '#0A7EA4'}
                            />

                            <text
                              x={b.x + b.barW / 2}
                              y={orderChartGeometry.H - 8}
                              textAnchor="middle"
                              className={`text-[10px] font-mono ${
                                isActive ? 'fill-[#004A70] font-semibold' : 'fill-[#64748B]'
                              }`}
                            >
                              {mkh.length > 7 ? `${mkh.slice(0, 6)}…` : mkh}
                            </text>
                          </g>
                        );
                      })}
                    </svg>

                    {activeOrderCustomer && (
                      <div className="mt-3 flex flex-wrap items-center justify-between gap-2 rounded-xl border border-[#E5ECF2] bg-[#F7F9FB] px-3.5 py-2.5 text-xs">
                        <div className="flex items-center gap-2 min-w-0">
                          <span className="font-mono font-semibold text-[#004A70]">
                            {activeOrderCustomer.mkh}
                          </span>
                          <span className="truncate font-medium text-[#0F172A]">
                            {activeOrderCustomer.customerName}
                          </span>
                        </div>
                        <div className="flex flex-wrap items-center gap-3 tabular-nums-mono text-[#475569]">
                          <span>
                            Tổng Đơn:{' '}
                            <strong className="text-[#0A7EA4] font-mono">
                              {activeOrderCustomer.bkTotalOrders !== null
                                ? formatViNumber(Math.round(activeOrderCustomer.bkTotalOrders))
                                : 'Chưa thấy nhãn'}
                            </strong>
                          </span>
                          <span>
                            Dòng raw:{' '}
                            <strong className="text-[#0F172A] font-mono">
                              {formatViNumber(activeOrderCustomer.rowCount)}
                            </strong>
                          </span>
                          <span>
                            TB/đơn:{' '}
                            <strong className="text-[#0F172A] font-mono">
                              {activeOrderCustomer.bkTotalOrders && activeOrderCustomer.bkTotalOrders > 0
                                ? `${formatViNumber(
                                    Math.round(
                                      activeOrderCustomer.revenue / activeOrderCustomer.bkTotalOrders
                                    )
                                  )} đ`
                                : '—'}
                            </strong>
                          </span>
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              </div>

              {/* Row 2: Fee Composition Donut + BK Cước & VAT Summary Panel */}
              <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
                {/* Fee Composition Donut */}
                <div className="ghn-card p-5 lg:col-span-7 flex flex-col justify-between">
                  <div>
                    <h3 className="font-display text-base font-semibold text-[#0F172A]">
                      Cơ cấu các loại phí (DATA BI · AP+)
                    </h3>
                    <p className="mt-0.5 text-xs text-[#64748B]">
                      Tỷ trọng các khoản phí tính từ công thức AP+{' '}
                      {selectedMkhFilter !== 'ALL' ? `cho ${selectedMkhFilter}` : 'trên toàn nhóm đã học'}
                    </p>
                  </div>

                  {donutSegments.length === 0 ? (
                    <div className="py-12 text-center text-xs text-[#64748B]">
                      Không có dữ liệu phí dương để hiển thị cơ cấu.
                    </div>
                  ) : (
                    <div className="my-4 grid grid-cols-1 items-center gap-5 sm:grid-cols-12">
                      <div className="flex justify-center sm:col-span-5">
                        <svg viewBox="0 0 180 180" className="h-44 w-44" role="img" aria-label="Biểu đồ cơ cấu các loại phí">
                          <circle
                            cx="90"
                            cy="90"
                            r="64"
                            fill="none"
                            stroke="#EEF2F6"
                            strokeWidth="22"
                          />
                          <g transform="rotate(-90 90 90)">
                            {donutSegments.map((seg) => {
                              const isDimmed = hoveredFeeKey !== null && hoveredFeeKey !== seg.key;
                              return (
                                <circle
                                  key={seg.key}
                                  cx="90"
                                  cy="90"
                                  r="64"
                                  fill="none"
                                  stroke={seg.color}
                                  strokeWidth={hoveredFeeKey === seg.key ? '26' : '22'}
                                  strokeDasharray={seg.dashArray}
                                  strokeDashoffset={seg.dashOffset}
                                  opacity={isDimmed ? 0.35 : 1}
                                  className="cursor-pointer transition-all duration-150"
                                  onMouseEnter={() => setHoveredFeeKey(seg.key)}
                                  onMouseLeave={() => setHoveredFeeKey(null)}
                                />
                              );
                            })}
                          </g>
                          <text
                            x="90"
                            y="86"
                            textAnchor="middle"
                            className="fill-[#64748B] text-[10px] font-medium"
                          >
                            Tổng phí AP+
                          </text>
                          <text
                            x="90"
                            y="104"
                            textAnchor="middle"
                            className="fill-[#0F172A] text-sm font-bold font-mono"
                          >
                            {formatCompactMoney(financialSummary.totalCategorizedFeeSum)}
                          </text>
                        </svg>
                      </div>

                      <div className="space-y-2.5 sm:col-span-7">
                        {donutSegments.map((seg) => {
                          const isHovered = hoveredFeeKey === seg.key;
                          return (
                            <div
                              key={seg.key}
                              onMouseEnter={() => setHoveredFeeKey(seg.key)}
                              onMouseLeave={() => setHoveredFeeKey(null)}
                              className={`flex items-center justify-between gap-2 rounded-lg px-2 py-1.5 text-xs transition-colors cursor-pointer ${
                                isHovered ? 'bg-[#EDF4F8]' : 'hover:bg-[#F7F9FB]'
                              }`}
                            >
                              <div className="flex items-center gap-2 min-w-0">
                                <span
                                  className="h-2.5 w-2.5 shrink-0 rounded-xs"
                                  style={{ backgroundColor: seg.color }}
                                />
                                <span className="truncate font-medium text-[#0F172A]" title={seg.label}>
                                  {seg.label}
                                </span>
                              </div>
                              <div className="flex items-center gap-2.5 shrink-0 font-mono tabular-nums-mono">
                                <span className="font-semibold text-[#004A70]">{seg.pct}%</span>
                                <span className="text-[#475569]">
                                  {formatCompactMoney(seg.sum)}
                                </span>
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  )}

                  <div className="border-t border-[#E5ECF2] pt-3 text-[11px] text-[#64748B]">
                    Rê chuột vào từng khoản phí để đối chiếu trực tiếp trên biểu đồ tròn và cột xếp chồng AP+.
                  </div>
                </div>

                {/* BK Summary Box Breakdown Panel */}
                <div className="ghn-card p-5 lg:col-span-5 flex flex-col justify-between space-y-4">
                  <div>
                    <h3 className="font-display text-base font-semibold text-[#0F172A]">
                      Tổng hợp bảng nhỏ trên sheet BK
                    </h3>
                    <p className="mt-0.5 text-xs text-[#64748B]">
                      Đọc chính xác theo 4 nhãn chuẩn trên từng hồ sơ BK: Tổng Đơn, Cước, VAT, Tổng Cước
                    </p>
                  </div>

                  <div className="divide-y divide-[#EEF2F6] rounded-xl border border-[#E5ECF2] bg-[#F7F9FB]">
                    <div className="flex items-center justify-between px-4 py-3 text-xs">
                      <span className="font-medium text-[#475569]">Tổng Đơn (BK)</span>
                      <span className="font-mono text-sm font-bold text-[#0A7EA4] tabular-nums-mono">
                        {formatViNumber(Math.round(financialSummary.totalOrders))}
                      </span>
                    </div>
                    <div className="flex items-center justify-between px-4 py-3 text-xs">
                      <span className="font-medium text-[#475569]">Cước trước VAT (BK)</span>
                      <span className="font-mono text-sm font-semibold text-[#0F172A] tabular-nums-mono">
                        {formatViNumber(Math.round(financialSummary.totalFreightFee))} đ
                      </span>
                    </div>
                    <div className="flex items-center justify-between px-4 py-3 text-xs">
                      <span className="font-medium text-[#475569]">VAT (BK)</span>
                      <span className="font-mono text-sm font-semibold text-[#F26522] tabular-nums-mono">
                        {formatViNumber(Math.round(financialSummary.totalVatFee))} đ
                      </span>
                    </div>
                    <div className="flex items-center justify-between bg-[#EDF4F8] px-4 py-3 text-xs rounded-b-xl">
                      <span className="font-semibold text-[#004A70]">Tổng Cước = Doanh thu (BK)</span>
                      <span className="font-mono text-base font-bold text-[#004A70] tabular-nums-mono">
                        {formatViNumber(Math.round(financialSummary.totalRevenue))} đ
                      </span>
                    </div>
                  </div>

                  <div className="text-[11px] text-[#64748B] space-y-1">
                    <div className="flex items-center justify-between">
                      <span>Tổng phí thành phần AP+ (DATA BI):</span>
                      <span className="font-mono font-semibold text-[#0F172A] tabular-nums-mono">
                        {formatViNumber(Math.round(financialSummary.totalComponentFees))} đ
                      </span>
                    </div>
                    <div className="flex items-center justify-between">
                      <span>Khách khớp đủ Cước / VAT / Tổng Đơn:</span>
                      <span className="font-mono font-semibold text-[#0F172A] tabular-nums-mono">
                        {financialSummary.matchedFreightAndVatCount} / {financialSummary.matchedTotalOrdersCount} / {scopedItems.length}
                      </span>
                    </div>
                  </div>
                </div>
              </div>

              {/* Detailed Financial Table per Learned Customer */}
              <div className="ghn-card p-5 space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h3 className="font-display text-base font-semibold text-[#0F172A]">
                      Chi tiết Tổng Đơn, Cước, VAT &amp; Tổng Cước theo khách hàng ({filteredTableItems.length})
                    </h3>
                    <p className="mt-0.5 text-xs text-[#64748B]">
                      Bấm vào một dòng để xem bảng nhỏ BK đối chiếu cùng toàn bộ cột phí AP+
                    </p>
                  </div>

                  <div className="relative w-full sm:w-64">
                    <Search className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-[#64748B]" />
                    <input
                      type="text"
                      value={tableSearch}
                      onChange={(e) => setTableSearch(e.target.value)}
                      placeholder="Lọc theo MKH hoặc tên..."
                      className="ghn-input min-h-[36px] w-full bg-[#F7F9FB] py-1.5 pl-9 pr-3 text-xs focus:bg-white"
                    />
                  </div>
                </div>

                <div className="overflow-x-auto rounded-xl border border-[#E5ECF2]">
                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="border-b border-[#E5ECF2] bg-[#F7F9FB] font-semibold text-[#64748B]">
                        <th className="w-8 px-3 py-2.5" />
                        <th className="px-3 py-2.5">MKH</th>
                        <th className="px-3 py-2.5">Khách hàng</th>
                        <th className="px-3 py-2.5 text-right">Tổng Đơn (BK)</th>
                        <th className="px-3 py-2.5 text-right">Cước (BK)</th>
                        <th className="px-3 py-2.5 text-right">VAT (BK)</th>
                        <th className="px-3 py-2.5 text-right">Tổng Cước (BK)</th>
                        <th className="px-3 py-2.5 text-right">Phí TP (AP+)</th>
                        <th className="px-3 py-2.5 text-right">Trạng thái</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#F1F5F9]">
                      {filteredTableItems.length === 0 ? (
                        <tr>
                          <td colSpan={9} className="px-3 py-6 text-center text-[#64748B]">
                            Không tìm thấy khách hàng khớp "{tableSearch}".
                          </td>
                        </tr>
                      ) : (
                        filteredTableItems.map((item: OverviewCustomerRevenueItem) => {
                          const isExpanded = expandedRowMkh === item.mkh;
                          const missingBk =
                            !item.fatalError &&
                            (item.bkTotalFreight === null || item.bkTotalOrders === null);
                          return (
                            <Fragment key={item.mkh}>
                              <tr
                                onClick={() =>
                                  setExpandedRowMkh(isExpanded ? null : item.mkh)
                                }
                                className="h-[40px] cursor-pointer transition-colors hover:bg-[#F7F9FB]"
                              >
                                <td className="px-3 py-2 text-[#64748B]">
                                  {isExpanded ? (
                                    <ChevronDown className="h-3.5 w-3.5" />
                                  ) : (
                                    <ChevronRight className="h-3.5 w-3.5" />
                                  )}
                                </td>
                                <td className="whitespace-nowrap px-3 py-2 font-mono font-semibold text-[#004A70]">
                                  {item.mkh}
                                </td>
                                <td className="max-w-[200px] truncate px-3 py-2 font-medium text-[#0F172A]">
                                  {item.customerName}
                                </td>
                                <td className="whitespace-nowrap px-3 py-2 text-right font-mono font-semibold text-[#0A7EA4] tabular-nums-mono">
                                  {item.bkTotalOrders !== null
                                    ? formatViNumber(Math.round(item.bkTotalOrders))
                                    : '—'}
                                </td>
                                <td className="whitespace-nowrap px-3 py-2 text-right font-mono text-[#0F172A] tabular-nums-mono">
                                  {item.bkFreightFee !== null
                                    ? formatViNumber(Math.round(item.bkFreightFee))
                                    : '—'}
                                </td>
                                <td className="whitespace-nowrap px-3 py-2 text-right font-mono text-[#475569] tabular-nums-mono">
                                  {item.bkVatFee !== null
                                    ? formatViNumber(Math.round(item.bkVatFee))
                                    : '—'}
                                </td>
                                <td className="whitespace-nowrap px-3 py-2 text-right font-mono font-semibold text-[#004A70] tabular-nums-mono">
                                  {item.bkTotalFreight !== null
                                    ? formatViNumber(Math.round(item.bkTotalFreight))
                                    : '—'}
                                </td>
                                <td className="whitespace-nowrap px-3 py-2 text-right font-mono text-[#475569] tabular-nums-mono">
                                  {formatViNumber(Math.round(item.componentFeeTotal))}
                                </td>
                                <td className="whitespace-nowrap px-3 py-2 text-right">
                                  {item.fatalError ? (
                                    <span className="font-medium text-[#DC2626]">Lỗi chạy</span>
                                  ) : item.errorCellCount > 0 ? (
                                    <span className="font-medium text-[#F26522] tabular-nums-mono">
                                      {item.errorCellCount} ô lỗi
                                    </span>
                                  ) : missingBk ? (
                                    <span className="font-medium text-[#D97706]">Thiếu nhãn BK</span>
                                  ) : (
                                    <span className="font-medium text-[#16A34A]">Sạch lỗi</span>
                                  )}
                                </td>
                              </tr>

                              {isExpanded && (
                                <tr className="bg-[#F7F9FB]">
                                  <td colSpan={9} className="p-4 space-y-3">
                                    <div className="flex flex-wrap items-center justify-between gap-3">
                                      <div className="text-xs text-[#334155]">
                                        Bảng nhỏ sheet BK &amp; các cột phí AP+ của{' '}
                                        <strong className="text-[#0F172A]">
                                          {item.mkh} · {item.customerName}
                                        </strong>
                                        {item.missingMappingCount > 0 && (
                                          <span className="ml-2 text-[#F26522]">
                                            (Thiếu {item.missingMappingCount} cột raw so với mẫu)
                                          </span>
                                        )}
                                      </div>
                                      <button
                                        type="button"
                                        onClick={(e) => {
                                          e.stopPropagation();
                                          onSelectProfileForTest(item.mkh);
                                        }}
                                        className="text-xs font-semibold text-[#004A70] hover:underline whitespace-nowrap"
                                      >
                                        Tự kiểm tra hồ sơ →
                                      </button>
                                    </div>

                                    {!item.fatalError && (
                                      <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
                                        <div className="rounded-xl border border-[#E5ECF2] bg-white px-3.5 py-2.5">
                                          <div className="text-[11px] text-[#64748B]">Tổng Đơn (BK)</div>
                                          <div className="mt-1 font-mono text-sm font-bold text-[#0A7EA4] tabular-nums-mono">
                                            {item.bkTotalOrders !== null
                                              ? formatViNumber(Math.round(item.bkTotalOrders))
                                              : 'Chưa thấy nhãn'}
                                          </div>
                                        </div>
                                        <div className="rounded-xl border border-[#E5ECF2] bg-white px-3.5 py-2.5">
                                          <div className="text-[11px] text-[#64748B]">Cước (BK)</div>
                                          <div className="mt-1 font-mono text-sm font-semibold text-[#0F172A] tabular-nums-mono">
                                            {item.bkFreightFee !== null
                                              ? `${formatViNumber(Math.round(item.bkFreightFee))} đ`
                                              : 'Chưa thấy nhãn'}
                                          </div>
                                        </div>
                                        <div className="rounded-xl border border-[#E5ECF2] bg-white px-3.5 py-2.5">
                                          <div className="text-[11px] text-[#64748B]">VAT (BK)</div>
                                          <div className="mt-1 font-mono text-sm font-semibold text-[#F26522] tabular-nums-mono">
                                            {item.bkVatFee !== null
                                              ? `${formatViNumber(Math.round(item.bkVatFee))} đ`
                                              : 'Chưa thấy nhãn'}
                                          </div>
                                        </div>
                                        <div className="rounded-xl border border-[#E5ECF2] bg-white px-3.5 py-2.5">
                                          <div className="text-[11px] text-[#64748B]">Tổng Cước (BK)</div>
                                          <div className="mt-1 font-mono text-sm font-bold text-[#004A70] tabular-nums-mono">
                                            {item.bkTotalFreight !== null
                                              ? `${formatViNumber(Math.round(item.bkTotalFreight))} đ`
                                              : 'Chưa thấy nhãn'}
                                          </div>
                                        </div>
                                      </div>
                                    )}

                                    {item.fatalError ? (
                                      <div className="text-xs text-[#DC2626]">
                                        Lỗi tính toán: {item.fatalError}
                                      </div>
                                    ) : (
                                      <div className="overflow-x-auto rounded-xl border border-[#E5ECF2] bg-white">
                                        <table className="w-full border-collapse text-left text-xs">
                                          <thead>
                                            <tr className="border-b border-[#E5ECF2] bg-[#F7F9FB] text-[#64748B]">
                                              <th className="px-3 py-2">Cột</th>
                                              <th className="px-3 py-2">Tên cột phí</th>
                                              <th className="px-3 py-2">Phân loại</th>
                                              <th className="px-3 py-2 text-right">Số dòng hợp lệ</th>
                                              <th className="px-3 py-2 text-right">Ô lỗi</th>
                                              <th className="px-3 py-2 text-right">Giá trị tổng (VND)</th>
                                            </tr>
                                          </thead>
                                          <tbody className="divide-y divide-[#F1F5F9]">
                                            {item.feeTotals.map((ft) => {
                                              const isComponent = item.componentFees.some(
                                                (cf) => cf.colIndex === ft.colIndex
                                              );
                                              return (
                                                <tr key={ft.colIndex} className="hover:bg-[#F7F9FB]">
                                                  <td className="px-3 py-1.5 font-mono font-semibold text-[#004A70]">
                                                    {ft.colLetter}
                                                  </td>
                                                  <td className="px-3 py-1.5 font-medium text-[#0F172A]">
                                                    {ft.headerName}
                                                  </td>
                                                  <td className="px-3 py-1.5 text-[#64748B]">
                                                    {isComponent
                                                      ? 'Phí thành phần AP+'
                                                      : 'Cột phụ / tra cứu'}
                                                  </td>
                                                  <td className="px-3 py-1.5 text-right font-mono tabular-nums-mono">
                                                    {formatViNumber(ft.validCount)}
                                                  </td>
                                                  <td
                                                    className={`px-3 py-1.5 text-right font-mono tabular-nums-mono ${
                                                      ft.errorCount > 0 ? 'text-[#F26522] font-semibold' : 'text-[#64748B]'
                                                    }`}
                                                  >
                                                    {formatViNumber(ft.errorCount)}
                                                  </td>
                                                  <td className="px-3 py-1.5 text-right font-mono font-semibold text-[#0F172A] tabular-nums-mono">
                                                    {formatViNumber(Math.round(ft.numericSum))}
                                                  </td>
                                                </tr>
                                              );
                                            })}
                                          </tbody>
                                        </table>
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
            </>
          )}
        </div>
      )}
    </section>
  );
}
