import type {
  ConfirmedDiscrepancyRule,
  CustomerProfile,
  DiagnosticGroupSummary,
} from '../types/domain';
import { colIndexToLetter } from './formulaUtils';

function hash128Hex(input: string): string {
  let h1 = 0x811c9dc5;
  let h2 = 0x9e3779b9;
  for (let i = 0; i < input.length; i++) {
    const c = input.charCodeAt(i);
    h1 ^= c;
    h1 = Math.imul(h1, 0x01000193);
    h2 ^= (c + i) & 0xffff;
    h2 = Math.imul(h2, 0x85ebca6b);
  }
  const p1 = (h1 >>> 0).toString(16).padStart(8, '0');
  const p2 = (h2 >>> 0).toString(16).padStart(8, '0');
  let h3 = 0x243f6a88 ^ input.length;
  let h4 = 0x13198a2e;
  for (let i = input.length - 1; i >= 0; i--) {
    const c = input.charCodeAt(i);
    h3 = Math.imul(h3 ^ c, 0xc2b2ae35);
    h4 = Math.imul(h4 ^ (c << 1), 0x27d4eb2f);
  }
  const p3 = (h3 >>> 0).toString(16).padStart(8, '0');
  const p4 = (h4 >>> 0).toString(16).padStart(8, '0');
  return `${p1}${p2}${p3}${p4}`;
}

export function normalizeHeaderForRule(raw?: string): string {
  if (!raw) return '';
  return raw
    .trim()
    .replace(/^[A-Z]{1,4}\s*-\s*/, '')
    .replace(/\s+/g, ' ')
    .toLowerCase();
}

function isGenericSheetColHeader(normHeader: string): boolean {
  return /^[^()]+\([a-z]{1,4}\)$/i.test(normHeader) || /^cột\s+[a-z]{1,4}$/i.test(normHeader);
}

export function extractColLetterFromMismatch(mismatch: {
  col?: number;
  address?: string;
  colHeader?: string;
}): string {
  if (typeof mismatch.col === 'number' && mismatch.col >= 1) {
    return colIndexToLetter(mismatch.col);
  }
  const addrMatch = mismatch.address?.trim().match(/^([A-Z]+)/i);
  if (addrMatch) {
    return addrMatch[1].toUpperCase();
  }
  const labelMatch = mismatch.colHeader?.trim().match(/^([A-Z]{1,4})\s*-/);
  if (labelMatch) {
    return labelMatch[1].toUpperCase();
  }
  return 'A';
}

export function buildConfirmedRuleKey(params: {
  sheetName: string;
  colLetter: string;
  colHeader: string;
  diagnosedCause: string;
}): string {
  const normHeader = normalizeHeaderForRule(params.colHeader);
  const normSheet = params.sheetName.trim().toLowerCase();
  const normCol = params.colLetter.trim().toUpperCase();
  const normCause = params.diagnosedCause.trim().toLowerCase();
  const colPart =
    normHeader && !isGenericSheetColHeader(normHeader)
      ? normHeader
      : `${normSheet}::${normCol}`;
  return `${colPart}::${normCause}`.slice(0, 300);
}

export function buildConfirmedRuleFromDiagnosticGroup(
  group: DiagnosticGroupSummary,
  profile: { mkh: string; customerName: string },
  confirmedByEmail?: string
): ConfirmedDiscrepancyRule {
  const colLetter =
    group.colLetter?.trim().toUpperCase() ||
    group.sampleAddress.trim().match(/^([A-Z]+)/i)?.[1]?.toUpperCase() ||
    group.colLabel.trim().match(/^([A-Z]{1,4})\s*-/)?.[1]?.toUpperCase() ||
    'A';
  const rawHeader =
    group.colHeader?.trim() ||
    group.colLabel.trim().replace(/^[A-Z]{1,4}\s*-\s*/, '').trim() ||
    group.colLabel.trim() ||
    colLetter;

  const ruleKey = buildConfirmedRuleKey({
    sheetName: group.sheetName,
    colLetter,
    colHeader: rawHeader,
    diagnosedCause: group.diagnosedCause,
  });

  return {
    id: `conf_${hash128Hex(ruleKey)}`,
    ruleKey,
    sheetName: group.sheetName.trim().slice(0, 120) || 'DATA BI',
    colLetter: colLetter.slice(0, 16) || 'A',
    colHeader: rawHeader.slice(0, 200) || colLetter,
    colLabel: group.colLabel.trim().slice(0, 220) || colLetter,
    diagnosedCause: group.diagnosedCause.trim().slice(0, 500),
    suggestedRule:
      group.suggestedRule.trim().slice(0, 1000) ||
      'Đã xác nhận kết quả tính toán là đúng khi đối chiếu bảng kê.',
    sourceMkh: profile.mkh.trim().slice(0, 120),
    sourceCustomerName: (profile.customerName || profile.mkh).trim().slice(0, 250),
    confirmedAt: new Date().toISOString(),
    ...(confirmedByEmail ? { confirmedByEmail } : {}),
  };
}

export function doesMismatchMatchConfirmedRule(
  mismatch: {
    sheetName: string;
    col?: number;
    address?: string;
    colHeader?: string;
    diagnosedCause: string;
  },
  rules: ConfirmedDiscrepancyRule[]
): ConfirmedDiscrepancyRule | undefined {
  if (!rules || rules.length === 0) return undefined;
  const normCause = mismatch.diagnosedCause.trim().toLowerCase();
  const normSheet = mismatch.sheetName.trim().toLowerCase();
  const colLetter = extractColLetterFromMismatch(mismatch);
  const normHeader = normalizeHeaderForRule(mismatch.colHeader);

  for (const rule of rules) {
    if (rule.diagnosedCause.trim().toLowerCase() !== normCause) {
      continue;
    }
    const ruleHeader = normalizeHeaderForRule(rule.colHeader);
    const sameNamedHeader =
      Boolean(normHeader) &&
      Boolean(ruleHeader) &&
      !isGenericSheetColHeader(normHeader) &&
      !isGenericSheetColHeader(ruleHeader) &&
      normHeader === ruleHeader;
    const sameSheetCol =
      rule.sheetName.trim().toLowerCase() === normSheet &&
      rule.colLetter.trim().toUpperCase() === colLetter;

    if (sameNamedHeader || sameSheetCol) {
      return rule;
    }
  }
  return undefined;
}

export function isCalibrationMismatchWarning(warning: string): boolean {
  return (
    warning.startsWith('Khi đối chiếu lại ') &&
    warning.includes('ô chưa khớp')
  );
}

export function computeEffectiveProfileCalibration(
  profile: CustomerProfile,
  confirmedRules: ConfirmedDiscrepancyRule[]
): {
  totalChecked: number;
  matchedCount: number;
  mismatchedCount: number;
  matchRate: number | null;
  effectiveWarnings: string[];
  confirmedResolvedCount: number;
} {
  const totalChecked = profile.learningCalibration?.totalChecked ?? 0;
  const rawMatched = profile.learningCalibration?.matchedCount ?? 0;
  const rawMismatched = profile.learningCalibration?.mismatchedCount ?? 0;
  const sampleMismatches = profile.learningCalibration?.sampleMismatches ?? [];

  if (
    totalChecked === 0 ||
    rawMismatched === 0 ||
    confirmedRules.length === 0 ||
    sampleMismatches.length === 0
  ) {
    const baseWarnings =
      rawMismatched === 0
        ? profile.warnings.filter((w) => !isCalibrationMismatchWarning(w))
        : profile.warnings;
    return {
      totalChecked,
      matchedCount: rawMatched,
      mismatchedCount: rawMismatched,
      matchRate: totalChecked > 0 ? Math.round((rawMatched / totalChecked) * 1000) / 10 : null,
      effectiveWarnings: baseWarnings,
      confirmedResolvedCount: 0,
    };
  }

  const remainingSamples = sampleMismatches.filter(
    (m) => !doesMismatchMatchConfirmedRule(m, confirmedRules)
  );
  const confirmedInSample = sampleMismatches.length - remainingSamples.length;

  if (confirmedInSample === 0) {
    return {
      totalChecked,
      matchedCount: rawMatched,
      mismatchedCount: rawMismatched,
      matchRate: Math.round((rawMatched / totalChecked) * 1000) / 10,
      effectiveWarnings: profile.warnings,
      confirmedResolvedCount: 0,
    };
  }

  let effectiveMismatched: number;
  if (remainingSamples.length === 0) {
    effectiveMismatched = 0;
  } else {
    const resolvedRatio = confirmedInSample / sampleMismatches.length;
    const estimatedResolved = Math.round(rawMismatched * resolvedRatio);
    effectiveMismatched = Math.max(remainingSamples.length, rawMismatched - estimatedResolved);
  }

  const effectiveMatched = Math.min(totalChecked, totalChecked - effectiveMismatched);
  const effectiveWarnings =
    effectiveMismatched === 0
      ? profile.warnings.filter((w) => !isCalibrationMismatchWarning(w))
      : profile.warnings;

  return {
    totalChecked,
    matchedCount: effectiveMatched,
    mismatchedCount: effectiveMismatched,
    matchRate: Math.round((effectiveMatched / totalChecked) * 1000) / 10,
    effectiveWarnings,
    confirmedResolvedCount: Math.max(0, rawMismatched - effectiveMismatched),
  };
}
