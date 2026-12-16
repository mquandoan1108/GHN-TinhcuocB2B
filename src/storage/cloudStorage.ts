import JSZip from 'jszip';
import {
  collection,
  deleteDoc,
  deleteField,
  doc,
  getDoc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  Timestamp,
  writeBatch,
  updateDoc,
} from 'firebase/firestore';
import type {
  BackupPayload,
  ConfirmedDiscrepancyRule,
  CustomerProfile,
  ErrorLogEntry,
  LearningCalibrationReport,
  SelfTestCellSnapshot,
} from '../types/domain';
import {
  auth,
  db,
  logFirestoreFallback,
  OperationType,
  type FirestoreFailureKind,
} from '../firebase';
import {
  deleteConfirmedRule as deleteLocalConfirmedRule,
  deleteErrorLog as deleteLocalErrorLog,
  deleteProfile as deleteLocalProfile,
  ensureDefaultGlobalRules as ensureDefaultGlobalRulesLocal,
  exportFullBackup as exportFullBackupLocal,
  getAllConfirmedRules as getLocalConfirmedRules,
  getAllErrorLogs as getLocalErrorLogs,
  getAllProfiles as getLocalProfiles,
  importFullBackup as importFullBackupLocal,
  renameProfile as renameLocalProfile,
  saveConfirmedRulesBatch as saveLocalConfirmedRulesBatch,
  saveErrorLog as saveLocalErrorLog,
  saveErrorLogsBatch as saveLocalErrorLogsBatch,
  saveProfile as saveLocalProfile,
} from './indexedDb';

const PROFILE_PAYLOAD_VERSION = 1;
const CHUNK_CHAR_LIMIT = 550_000;
const MAX_CHUNKS_PER_PROFILE = 100;
const INITIAL_SYNC_FLAG_KEY = 'dsbk_initial_cloud_sync_done_v1';
const GLOBAL_DASH_ZERO_SEEDED_KEY = 'dsbk_cloud_seeded_global_dash_zero_v1';
const GLOBAL_MAX_ROWS_SEEDED_KEY = 'dsbk_cloud_seeded_global_max_rows_v1';

export interface CloudSyncFallbackStatus {
  active: boolean;
  kind: FirestoreFailureKind | null;
  message: string | null;
  path: string | null;
}

let fallbackStatus: CloudSyncFallbackStatus = {
  active: false,
  kind: null,
  message: null,
  path: null,
};

const fallbackListeners = new Set<(status: CloudSyncFallbackStatus) => void>();

function notifyFallbackListeners() {
  for (const listener of fallbackListeners) {
    try {
      listener(fallbackStatus);
    } catch {
      // ignore listener errors
    }
  }
}

export function getCloudFallbackStatus(): CloudSyncFallbackStatus {
  return fallbackStatus;
}

export function subscribeCloudFallback(
  listener: (status: CloudSyncFallbackStatus) => void
): () => void {
  fallbackListeners.add(listener);
  return () => {
    fallbackListeners.delete(listener);
  };
}

export function resetCloudFallbackStatus(): void {
  fallbackStatus = { active: false, kind: null, message: null, path: null };
  notifyFallbackListeners();
}

export function activateManualLocalFallback(reasonMessage?: string): void {
  fallbackStatus = {
    active: true,
    kind: 'offline',
    message:
      reasonMessage ??
      'Đang làm việc ở chế độ cục bộ trên trình duyệt. Dữ liệu chỉ lưu trên máy này cho đến khi kết nối lại Firebase.',
    path: null,
  };
  notifyFallbackListeners();
}

function formatFallbackMessage(kind: FirestoreFailureKind): string {
  if (kind === 'permission') {
    return 'Tài khoản hiện tại chưa được cấp quyền đồng bộ trên máy chủ Firebase (hoặc quy tắc bảo mật chưa cập nhật). Ứng dụng đã tự chuyển sang dùng dữ liệu cục bộ trên trình duyệt.';
  }
  if (kind === 'quota') {
    return 'Hạn mức đọc/ghi miễn phí Firebase hôm nay đã tạm hết. Ứng dụng đã tự chuyển sang dùng dữ liệu cục bộ trên trình duyệt.';
  }
  if (kind === 'offline') {
    return 'Không thể kết nối tới Firebase (mất mạng hoặc ngoại tuyến). Ứng dụng đã tự chuyển sang dùng dữ liệu cục bộ trên trình duyệt.';
  }
  return 'Đồng bộ Firebase gặp sự cố tạm thời. Ứng dụng đã tự chuyển sang dùng dữ liệu cục bộ trên trình duyệt.';
}

function triggerLocalFallback(
  error: unknown,
  operationType: OperationType,
  path: string | null
): void {
  const { kind } = logFirestoreFallback(error, operationType, path);
  fallbackStatus = {
    active: true,
    kind,
    message: formatFallbackMessage(kind),
    path,
  };
  notifyFallbackListeners();
}

function shouldUseLocalOnly(): boolean {
  return fallbackStatus.active || !auth.currentUser?.uid;
}

interface CloudCustomerProfileDoc {
  profileId: string;
  mkh: string;
  customerName: string;
  learnedAt: string;
  sourceFileName: string;
  dataBiSheetName: string;
  bkSheetName: string;
  dataBiHeaderRow: number;
  dataBiStartRow: number;
  rawHeaders: string[];
  mkhColIndex: number;
  nameColIndex: number;
  splitRule: CustomerProfile['splitRule'];
  formulaColumns: CustomerProfile['formulaColumns'];
  referenceSheetNames: string[];
  bkMeta: CustomerProfile['bkMeta'];
  rawRowCountInLearnedFile: number;
  calcConfig?: CustomerProfile['calcConfig'];
  learningCalibration?: CustomerProfile['learningCalibration'];
  warnings: string[];
  chunkCount: number;
  payloadVersion: number;
  createdByUid: string;
  updatedByUid: string;
  updatedByEmail?: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

interface CloudErrorLogDoc {
  id: string;
  clientCreatedAt: string;
  mkh: string;
  customerName: string;
  sheetName: string;
  cellOrColumn: string;
  calculatedValue: string;
  expectedValue: string;
  reasonOrRule: string;
  source: ErrorLogEntry['source'];
  createdByUid: string;
  createdByEmail?: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

interface CloudConfirmedRuleDoc {
  id: string;
  ruleKey: string;
  sheetName: string;
  colLetter: string;
  colHeader: string;
  colLabel: string;
  diagnosedCause: string;
  suggestedRule: string;
  sourceMkh: string;
  sourceCustomerName: string;
  clientConfirmedAt: string;
  confirmedByUid: string;
  confirmedByEmail?: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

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

export function mkhToProfileId(mkh: string): string {
  const trimmed = mkh.trim();
  if (/^[a-zA-Z0-9_\-]+$/.test(trimmed) && trimmed.length <= 100) {
    return `mkh_${trimmed}`;
  }
  const safeSlug = trimmed
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9_\-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 48);
  const hash = hash128Hex(trimmed);
  return safeSlug ? `mkh_${safeSlug}_${hash}` : `mkh_${hash}`;
}

export function sanitizeLogId(rawId: string): string {
  const trimmed = rawId.trim();
  if (/^[a-zA-Z0-9_\-]+$/.test(trimmed) && trimmed.length >= 1 && trimmed.length <= 128) {
    return trimmed;
  }
  return `err_${hash128Hex(trimmed || String(Date.now()))}`;
}

function stripUndefined<T>(value: T): T {
  if (Array.isArray(value)) {
    return value.map((item) => stripUndefined(item)) as unknown as T;
  }
  if (value !== null && typeof value === 'object') {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
      if (v !== undefined) {
        out[k] = stripUndefined(v);
      }
    }
    return out as T;
  }
  return value;
}

function timestampToIso(ts: Timestamp | undefined, fallback: string): string {
  if (ts && typeof ts.toDate === 'function') {
    return ts.toDate().toISOString();
  }
  return fallback;
}

function requireAuthIdentity(): { uid: string; email?: string } {
  const user = auth.currentUser;
  if (!user?.uid) {
    throw new Error('Phiên đăng nhập Google chưa sẵn sàng. Vui lòng đăng nhập lại.');
  }
  const email = user.email?.trim().toLowerCase().slice(0, 128);
  return { uid: user.uid, email: email || undefined };
}

async function compressProfilePayload(
  templateWorkbookBase64: string,
  selfTestSnapshots: SelfTestCellSnapshot[]
): Promise<string[]> {
  const payload = {
    templateWorkbookBase64: templateWorkbookBase64 || '',
    selfTestSnapshots: Array.isArray(selfTestSnapshots) ? selfTestSnapshots : [],
  };
  if (!payload.templateWorkbookBase64 && payload.selfTestSnapshots.length === 0) {
    return [];
  }
  const zip = new JSZip();
  zip.file('payload.json', JSON.stringify(payload));
  const compressedBase64 = await zip.generateAsync({
    type: 'base64',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  if (!compressedBase64) return [];
  const chunks: string[] = [];
  for (let i = 0; i < compressedBase64.length; i += CHUNK_CHAR_LIMIT) {
    chunks.push(compressedBase64.slice(i, i + CHUNK_CHAR_LIMIT));
  }
  if (chunks.length > MAX_CHUNKS_PER_PROFILE) {
    throw new Error(
      `File mẫu Excel sau khi nén vẫn vượt giới hạn lưu trữ (${chunks.length}/${MAX_CHUNKS_PER_PROFILE} phần).`
    );
  }
  return chunks;
}

async function decompressProfileChunks(
  profileId: string,
  chunkCount: number
): Promise<{ templateWorkbookBase64: string; selfTestSnapshots: SelfTestCellSnapshot[] }> {
  if (chunkCount <= 0) {
    return { templateWorkbookBase64: '', selfTestSnapshots: [] };
  }
  const chunksPath = `customerProfiles/${profileId}/chunks`;
  const snap = await getDocs(query(collection(db, 'customerProfiles', profileId, 'chunks'), limit(120)));
  const ordered = snap.docs
    .map((d) => d.data() as { index?: number; data?: string })
    .sort((a, b) => (a.index ?? 0) - (b.index ?? 0));
  const joinedBase64 = ordered.map((c) => c.data ?? '').join('');
  if (!joinedBase64) {
    return { templateWorkbookBase64: '', selfTestSnapshots: [] };
  }
  const zip = await JSZip.loadAsync(joinedBase64, { base64: true });
  const jsonFile = zip.file('payload.json');
  if (!jsonFile) {
    return { templateWorkbookBase64: '', selfTestSnapshots: [] };
  }
  try {
    const parsed = JSON.parse(await jsonFile.async('string')) as {
      templateWorkbookBase64?: string;
      selfTestSnapshots?: SelfTestCellSnapshot[];
    };
    return {
      templateWorkbookBase64: parsed.templateWorkbookBase64 ?? '',
      selfTestSnapshots: Array.isArray(parsed.selfTestSnapshots) ? parsed.selfTestSnapshots : [],
    };
  } catch (error) {
    logFirestoreFallback(error, OperationType.LIST, chunksPath);
    return { templateWorkbookBase64: '', selfTestSnapshots: [] };
  }
}

function buildSanitizedProfileBase(
  profile: CustomerProfile,
  profileId: string,
  chunkCount: number,
  uid: string,
  email?: string
) {
  const mkh = (profile.mkh ?? '').trim().slice(0, 120);
  if (!mkh) {
    throw new Error('Mã khách hàng (MKH) không được để trống.');
  }
  const customerName = (profile.customerName || mkh).trim().slice(0, 250) || mkh;
  const learnedAt = (profile.learnedAt || new Date().toISOString()).slice(0, 64);
  const sourceFileName = (profile.sourceFileName || 'template.xlsx').slice(0, 260);
  const dataBiSheetName = (profile.dataBiSheetName || 'DATA BI').slice(0, 120);
  const bkSheetName = (profile.bkSheetName || 'BK').slice(0, 120);
  const dataBiHeaderRow = Math.min(5000, Math.max(1, Math.trunc(profile.dataBiHeaderRow || 1)));
  const dataBiStartRow = Math.min(5000, Math.max(1, Math.trunc(profile.dataBiStartRow || 2)));
  const rawHeaders = (Array.isArray(profile.rawHeaders) ? profile.rawHeaders : [])
    .slice(0, 60)
    .map((h) => String(h ?? ''));
  const mkhColIndex = Math.min(41, Math.max(1, Math.trunc(profile.mkhColIndex || 1)));
  const nameColIndex = Math.min(41, Math.max(1, Math.trunc(profile.nameColIndex || 1)));
  const splitRule = stripUndefined(
    profile.splitRule ?? { mode: 'separate', delimiter: '-', mkhPosition: 'first' }
  );
  const formulaColumns = (Array.isArray(profile.formulaColumns) ? profile.formulaColumns : [])
    .slice(0, 250)
    .map((col) => stripUndefined(col));
  const referenceSheetNames = (
    Array.isArray(profile.referenceSheetNames) ? profile.referenceSheetNames : []
  )
    .slice(0, 60)
    .map((s) => String(s ?? ''));
  const bkMeta = stripUndefined(
    profile.bkMeta ?? {
      sheetName: bkSheetName,
      mode: 'summary',
      summaryFormulasCount: 0,
      fixedRangeWarnings: [],
    }
  );
  const rawRowCountInLearnedFile = Math.min(
    1048576,
    Math.max(0, Math.trunc(profile.rawRowCountInLearnedFile || 0))
  );
  const warnings = (Array.isArray(profile.warnings) ? profile.warnings : [])
    .slice(0, 100)
    .map((w) => String(w ?? ''));

  const sanitizedCalibration = profile.learningCalibration
    ? stripUndefined({
        ...profile.learningCalibration,
        sampleMismatches: (profile.learningCalibration.sampleMismatches ?? []).slice(0, 25),
      })
    : undefined;

  const sanitizedCalcConfig = profile.calcConfig ? stripUndefined(profile.calcConfig) : undefined;

  return {
    profileId,
    mkh,
    customerName,
    learnedAt,
    sourceFileName,
    dataBiSheetName,
    bkSheetName,
    dataBiHeaderRow,
    dataBiStartRow,
    rawHeaders,
    mkhColIndex,
    nameColIndex,
    splitRule,
    formulaColumns,
    referenceSheetNames,
    bkMeta,
    rawRowCountInLearnedFile,
    warnings,
    chunkCount,
    payloadVersion: PROFILE_PAYLOAD_VERSION,
    updatedByUid: uid,
    ...(email ? { updatedByEmail: email } : {}),
    sanitizedCalcConfig,
    sanitizedCalibration,
  };
}

export async function getAllProfilesCloud(): Promise<CustomerProfile[]> {
  if (shouldUseLocalOnly()) {
    return getLocalProfiles();
  }

  const path = 'customerProfiles';
  let localCache: CustomerProfile[] = [];
  try {
    localCache = await getLocalProfiles();
  } catch {
    localCache = [];
  }

  try {
    const snap = await getDocs(query(collection(db, 'customerProfiles'), limit(500)));
    const snapDocs = snap.docs.map((d) => d.data() as CloudCustomerProfileDoc);
    const localByMkh = new Map(localCache.map((p) => [p.mkh, p]));

    const hydrated: CustomerProfile[] = await Promise.all(
      snapDocs.map(async (docData) => {
        const cloudUpdatedIso = timestampToIso(docData.updatedAt, docData.learnedAt);
        const cached = localByMkh.get(docData.mkh);
        const canReuseCachedPayload =
          cached &&
          cached.updatedAt === cloudUpdatedIso &&
          cached.learnedAt === docData.learnedAt &&
          (docData.chunkCount === 0 || Boolean(cached.templateWorkbookBase64));

        const payload = canReuseCachedPayload
          ? {
              templateWorkbookBase64: cached.templateWorkbookBase64,
              selfTestSnapshots: cached.selfTestSnapshots ?? [],
            }
          : await decompressProfileChunks(docData.profileId, docData.chunkCount ?? 0);

        const fullProfile: CustomerProfile = {
          mkh: docData.mkh,
          customerName: docData.customerName,
          learnedAt: docData.learnedAt,
          updatedAt: cloudUpdatedIso,
          sourceFileName: docData.sourceFileName,
          dataBiSheetName: docData.dataBiSheetName,
          bkSheetName: docData.bkSheetName,
          dataBiHeaderRow: docData.dataBiHeaderRow,
          dataBiStartRow: docData.dataBiStartRow,
          rawHeaders: docData.rawHeaders ?? [],
          mkhColIndex: docData.mkhColIndex,
          nameColIndex: docData.nameColIndex,
          splitRule: docData.splitRule,
          formulaColumns: docData.formulaColumns ?? [],
          referenceSheetNames: docData.referenceSheetNames ?? [],
          bkMeta: docData.bkMeta,
          templateWorkbookBase64: payload.templateWorkbookBase64,
          rawRowCountInLearnedFile: docData.rawRowCountInLearnedFile ?? 0,
          selfTestSnapshots: payload.selfTestSnapshots,
          ...(docData.calcConfig ? { calcConfig: docData.calcConfig } : {}),
          ...(docData.learningCalibration ? { learningCalibration: docData.learningCalibration } : {}),
          warnings: docData.warnings ?? [],
        };
        return fullProfile;
      })
    );

    try {
      const cloudMkhs = new Set(hydrated.map((p) => p.mkh));
      await Promise.all([
        ...hydrated.map((p) => saveLocalProfile(p)),
        ...localCache.filter((p) => !cloudMkhs.has(p.mkh)).map((p) => deleteLocalProfile(p.mkh)),
      ]);
    } catch {
      // Ignore local IndexedDB cache sync errors
    }

    return hydrated.sort((a, b) => a.mkh.localeCompare(b.mkh, 'vi'));
  } catch (error) {
    triggerLocalFallback(error, OperationType.LIST, path);
    return localCache;
  }
}

export async function saveProfileCloud(profile: CustomerProfile): Promise<void> {
  if (shouldUseLocalOnly()) {
    await saveLocalProfile(profile);
    return;
  }

  const { uid, email } = requireAuthIdentity();
  const profileId = mkhToProfileId(profile.mkh);
  const profilePath = `customerProfiles/${profileId}`;
  const profileRef = doc(db, 'customerProfiles', profileId);

  try {
    const chunks = await compressProfilePayload(
      profile.templateWorkbookBase64,
      profile.selfTestSnapshots
    );
    const base = buildSanitizedProfileBase(profile, profileId, chunks.length, uid, email);

    const existingSnap = await getDoc(profileRef);
    let oldChunkDocs: { ref: ReturnType<typeof doc> }[] = [];
    if (existingSnap.exists()) {
      const oldSnap = await getDocs(
        query(collection(db, 'customerProfiles', profileId, 'chunks'), limit(120))
      );
      oldChunkDocs = oldSnap.docs.map((d) => ({ ref: d.ref }));
    }

    const batch = writeBatch(db);
    const nonce = `${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;

    if (!existingSnap.exists()) {
      const createPayload: Record<string, unknown> = {
        profileId: base.profileId,
        mkh: base.mkh,
        customerName: base.customerName,
        learnedAt: base.learnedAt,
        sourceFileName: base.sourceFileName,
        dataBiSheetName: base.dataBiSheetName,
        bkSheetName: base.bkSheetName,
        dataBiHeaderRow: base.dataBiHeaderRow,
        dataBiStartRow: base.dataBiStartRow,
        rawHeaders: base.rawHeaders,
        mkhColIndex: base.mkhColIndex,
        nameColIndex: base.nameColIndex,
        splitRule: base.splitRule,
        formulaColumns: base.formulaColumns,
        referenceSheetNames: base.referenceSheetNames,
        bkMeta: base.bkMeta,
        rawRowCountInLearnedFile: base.rawRowCountInLearnedFile,
        warnings: base.warnings,
        chunkCount: base.chunkCount,
        payloadVersion: base.payloadVersion,
        createdByUid: uid,
        updatedByUid: uid,
        ...(email ? { updatedByEmail: email } : {}),
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
        ...(base.sanitizedCalcConfig ? { calcConfig: base.sanitizedCalcConfig } : {}),
        ...(base.sanitizedCalibration ? { learningCalibration: base.sanitizedCalibration } : {}),
      };
      batch.set(profileRef, createPayload);
    } else {
      const updatePayload: Record<string, unknown> = {
        customerName: base.customerName,
        learnedAt: base.learnedAt,
        sourceFileName: base.sourceFileName,
        dataBiSheetName: base.dataBiSheetName,
        bkSheetName: base.bkSheetName,
        dataBiHeaderRow: base.dataBiHeaderRow,
        dataBiStartRow: base.dataBiStartRow,
        rawHeaders: base.rawHeaders,
        mkhColIndex: base.mkhColIndex,
        nameColIndex: base.nameColIndex,
        splitRule: base.splitRule,
        formulaColumns: base.formulaColumns,
        referenceSheetNames: base.referenceSheetNames,
        bkMeta: base.bkMeta,
        rawRowCountInLearnedFile: base.rawRowCountInLearnedFile,
        warnings: base.warnings,
        chunkCount: base.chunkCount,
        payloadVersion: base.payloadVersion,
        updatedByUid: uid,
        ...(email ? { updatedByEmail: email } : {}),
        updatedAt: serverTimestamp(),
        calcConfig: base.sanitizedCalcConfig ?? deleteField(),
        learningCalibration: base.sanitizedCalibration ?? deleteField(),
      };
      batch.update(profileRef, updatePayload);
      for (const oldDoc of oldChunkDocs) {
        batch.delete(oldDoc.ref);
      }
    }

    chunks.forEach((chunkData, index) => {
      const chunkId = `c_${nonce}_${index}`;
      const chunkRef = doc(db, 'customerProfiles', profileId, 'chunks', chunkId);
      batch.set(chunkRef, {
        profileId,
        index,
        data: chunkData,
        createdByUid: uid,
        createdAt: serverTimestamp(),
      });
    });

    await batch.commit();
  } catch (error) {
    triggerLocalFallback(error, OperationType.WRITE, profilePath);
  }

  try {
    await saveLocalProfile(profile);
  } catch {
    // ignore local cache write errors
  }
}

export async function renameProfileCloud(
  mkh: string,
  newName: string
): Promise<CustomerProfile | null> {
  const trimmedName = newName.trim().slice(0, 250);
  if (!trimmedName) return null;

  if (shouldUseLocalOnly()) {
    return renameLocalProfile(mkh, trimmedName);
  }

  const { uid, email } = requireAuthIdentity();
  const profileId = mkhToProfileId(mkh);
  const profilePath = `customerProfiles/${profileId}`;

  try {
    await updateDoc(doc(db, 'customerProfiles', profileId), {
      customerName: trimmedName,
      updatedByUid: uid,
      ...(email ? { updatedByEmail: email } : {}),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    triggerLocalFallback(error, OperationType.UPDATE, profilePath);
  }

  try {
    return await renameLocalProfile(mkh, trimmedName);
  } catch {
    return null;
  }
}

export async function deleteProfileCloud(mkh: string): Promise<void> {
  if (shouldUseLocalOnly()) {
    await deleteLocalProfile(mkh);
    return;
  }

  requireAuthIdentity();
  const profileId = mkhToProfileId(mkh);
  const profilePath = `customerProfiles/${profileId}`;

  try {
    const chunkSnap = await getDocs(
      query(collection(db, 'customerProfiles', profileId, 'chunks'), limit(120))
    );
    const batch = writeBatch(db);
    for (const chunkDoc of chunkSnap.docs) {
      batch.delete(chunkDoc.ref);
    }
    batch.delete(doc(db, 'customerProfiles', profileId));
    await batch.commit();
  } catch (error) {
    triggerLocalFallback(error, OperationType.DELETE, profilePath);
  }

  try {
    await deleteLocalProfile(mkh);
  } catch {
    // ignore local cache deletion errors
  }
}

export async function updateProfileCalibrationCloud(
  mkh: string,
  params: {
    learningCalibration: LearningCalibrationReport;
    warnings: string[];
  }
): Promise<void> {
  const sanitizedCalibration = stripUndefined({
    ...params.learningCalibration,
    sampleMismatches: (params.learningCalibration.sampleMismatches ?? []).slice(0, 25),
  });
  const sanitizedWarnings = (Array.isArray(params.warnings) ? params.warnings : [])
    .slice(0, 100)
    .map((w) => String(w ?? ''));

  if (!shouldUseLocalOnly()) {
    const { uid, email } = requireAuthIdentity();
    const profileId = mkhToProfileId(mkh);
    const profilePath = `customerProfiles/${profileId}`;
    try {
      await updateDoc(doc(db, 'customerProfiles', profileId), {
        learningCalibration: sanitizedCalibration,
        warnings: sanitizedWarnings,
        updatedByUid: uid,
        ...(email ? { updatedByEmail: email } : {}),
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      triggerLocalFallback(error, OperationType.UPDATE, profilePath);
    }
  }

  try {
    const localList = await getLocalProfiles();
    const existing = localList.find((p) => p.mkh === mkh);
    if (existing) {
      await saveLocalProfile({
        ...existing,
        learningCalibration: sanitizedCalibration,
        warnings: sanitizedWarnings,
        updatedAt: new Date().toISOString(),
      });
    }
  } catch {
    // ignore local cache update errors
  }
}

function buildSanitizedErrorLog(entry: ErrorLogEntry, logId: string, uid: string, email?: string) {
  const source: ErrorLogEntry['source'] =
    entry.source === 'self_test' || entry.source === 'export_audit' || entry.source === 'manual'
      ? entry.source
      : 'manual';

  const mkh = (entry.mkh || 'TOÀN HỆ THỐNG').trim().slice(0, 120);
  const customerName = (entry.customerName || mkh).trim().slice(0, 250);
  const sheetName = (entry.sheetName || 'DATA BI').trim().slice(0, 120);
  const cellOrColumn = (entry.cellOrColumn || 'Không xác định').trim().slice(0, 250);
  const calculatedValue = String(entry.calculatedValue ?? '').slice(0, 500);
  const expectedValue = String(entry.expectedValue ?? '').slice(0, 500);
  const reasonOrRule = (entry.reasonOrRule || 'Ghi nhận sai sót đối soát').trim().slice(0, 2000);
  const clientCreatedAt = (entry.createdAt || new Date().toISOString()).slice(0, 64);

  return {
    id: logId,
    clientCreatedAt,
    mkh,
    customerName,
    sheetName,
    cellOrColumn,
    calculatedValue,
    expectedValue,
    reasonOrRule,
    source,
    createdByUid: uid,
    ...(email ? { createdByEmail: email } : {}),
  };
}

export async function getAllErrorLogsCloud(): Promise<ErrorLogEntry[]> {
  if (shouldUseLocalOnly()) {
    return getLocalErrorLogs();
  }

  const path = 'errorLogs';
  let loaded: ErrorLogEntry[] = [];
  try {
    const snap = await getDocs(query(collection(db, 'errorLogs'), limit(1000)));
    loaded = snap.docs.map((d) => {
      const data = d.data() as CloudErrorLogDoc;
      return {
        id: data.id ?? d.id,
        createdAt: data.clientCreatedAt || timestampToIso(data.createdAt, new Date().toISOString()),
        mkh: data.mkh,
        customerName: data.customerName,
        sheetName: data.sheetName,
        cellOrColumn: data.cellOrColumn,
        calculatedValue: data.calculatedValue ?? '',
        expectedValue: data.expectedValue ?? '',
        reasonOrRule: data.reasonOrRule,
        source: data.source,
      };
    });
  } catch (error) {
    triggerLocalFallback(error, OperationType.LIST, path);
    return getLocalErrorLogs();
  }

  try {
    const localLogs = await getLocalErrorLogs();
    const cloudIds = new Set(loaded.map((l) => l.id));
    await Promise.all([
      ...loaded.map((l) => saveLocalErrorLog(l)),
      ...localLogs.filter((l) => !cloudIds.has(l.id)).map((l) => deleteLocalErrorLog(l.id)),
    ]);
  } catch {
    // ignore local cache sync errors
  }

  return loaded.sort((a, b) => b.createdAt.localeCompare(a.createdAt));
}

export async function saveErrorLogCloud(entry: ErrorLogEntry): Promise<void> {
  const logId = sanitizeLogId(entry.id);
  if (shouldUseLocalOnly()) {
    await saveLocalErrorLog({ ...entry, id: logId });
    return;
  }

  const { uid, email } = requireAuthIdentity();
  const logPath = `errorLogs/${logId}`;
  const logRef = doc(db, 'errorLogs', logId);
  const sanitized = buildSanitizedErrorLog(entry, logId, uid, email);

  try {
    const existingSnap = await getDoc(logRef);
    const batch = writeBatch(db);
    if (!existingSnap.exists()) {
      batch.set(logRef, {
        ...sanitized,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } else {
      batch.update(logRef, {
        reasonOrRule: sanitized.reasonOrRule,
        expectedValue: sanitized.expectedValue,
        updatedAt: serverTimestamp(),
      });
    }
    await batch.commit();
  } catch (error) {
    triggerLocalFallback(error, OperationType.WRITE, logPath);
  }

  try {
    await saveLocalErrorLog({ ...entry, id: logId });
  } catch {
    // ignore local cache error
  }
}

export async function saveErrorLogsBatchCloud(
  entries: ErrorLogEntry[]
): Promise<{ addedCount: number; skippedDuplicates: number }> {
  if (entries.length === 0) return { addedCount: 0, skippedDuplicates: 0 };
  if (shouldUseLocalOnly()) {
    return saveLocalErrorLogsBatch(entries);
  }

  const { uid, email } = requireAuthIdentity();
  const existing = await getAllErrorLogsCloud();
  if (shouldUseLocalOnly()) {
    return saveLocalErrorLogsBatch(entries);
  }

  const existingKeys = new Set(
    existing.map(
      (e) =>
        `${e.mkh.trim().toLowerCase()}::${e.sheetName.trim().toLowerCase()}::${e.cellOrColumn.trim().toLowerCase()}::${e.reasonOrRule.trim().toLowerCase()}`
    )
  );
  const existingIds = new Set(existing.map((e) => e.id));

  const toWrite: ErrorLogEntry[] = [];
  let skippedDuplicates = 0;

  for (const entry of entries) {
    const logId = sanitizeLogId(entry.id);
    const key = `${entry.mkh.trim().toLowerCase()}::${entry.sheetName.trim().toLowerCase()}::${entry.cellOrColumn.trim().toLowerCase()}::${entry.reasonOrRule.trim().toLowerCase()}`;
    if (existingKeys.has(key) || existingIds.has(logId)) {
      skippedDuplicates++;
      continue;
    }
    existingKeys.add(key);
    existingIds.add(logId);
    toWrite.push({ ...entry, id: logId });
  }

  if (toWrite.length === 0) {
    return { addedCount: 0, skippedDuplicates };
  }

  const BATCH_LIMIT = 400;
  try {
    for (let i = 0; i < toWrite.length; i += BATCH_LIMIT) {
      const slice = toWrite.slice(i, i + BATCH_LIMIT);
      const batch = writeBatch(db);
      for (const entry of slice) {
        const logRef = doc(db, 'errorLogs', entry.id);
        const sanitized = buildSanitizedErrorLog(entry, entry.id, uid, email);
        batch.set(logRef, {
          ...sanitized,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      }
      await batch.commit();
    }
  } catch (error) {
    triggerLocalFallback(error, OperationType.WRITE, 'errorLogs');
    return saveLocalErrorLogsBatch(entries);
  }

  try {
    await Promise.all(toWrite.map((entry) => saveLocalErrorLog(entry)));
  } catch {
    // ignore local cache errors
  }

  return { addedCount: toWrite.length, skippedDuplicates };
}

export async function deleteErrorLogCloud(id: string): Promise<void> {
  if (shouldUseLocalOnly()) {
    await deleteLocalErrorLog(id);
    return;
  }

  requireAuthIdentity();
  const logId = sanitizeLogId(id);
  const logPath = `errorLogs/${logId}`;
  try {
    await deleteDoc(doc(db, 'errorLogs', logId));
  } catch (error) {
    triggerLocalFallback(error, OperationType.DELETE, logPath);
  }

  try {
    await deleteLocalErrorLog(id);
  } catch {
    // ignore local cache error
  }
}

export async function ensureDefaultGlobalRulesCloud(
  existingLogs?: ErrorLogEntry[]
): Promise<void> {
  if (shouldUseLocalOnly()) {
    await ensureDefaultGlobalRulesLocal();
    return;
  }

  let needDashZero = true;
  let needMaxRows = true;

  try {
    if (typeof localStorage !== 'undefined') {
      needDashZero = !localStorage.getItem(GLOBAL_DASH_ZERO_SEEDED_KEY);
      needMaxRows = !localStorage.getItem(GLOBAL_MAX_ROWS_SEEDED_KEY);
    }
  } catch {
    // ignore storage access issues
  }

  if (!needDashZero && !needMaxRows) return;

  const logs = existingLogs ?? (await getAllErrorLogsCloud());
  if (shouldUseLocalOnly()) {
    await ensureDefaultGlobalRulesLocal();
    return;
  }

  const existingIds = new Set(logs.map((l) => l.id));
  const nowIso = new Date().toISOString();
  const entriesToSeed: ErrorLogEntry[] = [];

  if (needDashZero && !existingIds.has('rule_global_dash_as_zero')) {
    entriesToSeed.push({
      id: 'rule_global_dash_as_zero',
      createdAt: nowIso,
      mkh: 'TOÀN HỆ THỐNG',
      customerName: 'Quy tắc chung mọi khách hàng',
      sheetName: 'DATA BI / BK',
      cellOrColumn: 'Kết quả gốc "-" / "—" / ô trống',
      calculatedValue: '0',
      expectedValue: '0 (gốc: -)',
      reasonOrRule:
        'Mặc định coi kết quả gốc hiển thị "-", "—" hoặc ô trống trong file Excel là số 0 khi đối chiếu cho mọi hồ sơ khách hàng.',
      source: 'self_test',
    });
  }

  if (needMaxRows && !existingIds.has('rule_global_max_rows_1048576')) {
    entriesToSeed.push({
      id: 'rule_global_max_rows_1048576',
      createdAt: nowIso,
      mkh: 'TOÀN HỆ THỐNG',
      customerName: 'Quy tắc chung mọi khách hàng',
      sheetName: 'BK / DATA BI',
      cellOrColumn: 'Phạm vi dòng lớn (:999999 / :1048576) & tổng hợp BK',
      calculatedValue: '#NAME? (giới hạn cũ 40.000 dòng)',
      expectedValue: 'Chuẩn Excel 1.048.576 dòng',
      reasonOrRule:
        'Mở rộng giới hạn lưới tính lên 1.048.576 dòng chuẩn Excel để các hàm tổng hợp nội bộ trên BK/DATA BI (COUNTA(E16:E999999), SUM(AF16:AF999999), AF10*8%) tính đúng và không báo nhầm lỗi file ngoài.',
      source: 'self_test',
    });
  }

  if (entriesToSeed.length > 0) {
    await saveErrorLogsBatchCloud(entriesToSeed);
  }

  if (!shouldUseLocalOnly()) {
    try {
      if (typeof localStorage !== 'undefined') {
        localStorage.setItem(GLOBAL_DASH_ZERO_SEEDED_KEY, '1');
        localStorage.setItem(GLOBAL_MAX_ROWS_SEEDED_KEY, '1');
      }
    } catch {
      // ignore storage access issues
    }
  }
}

function sanitizeConfirmedRuleId(rawId: string): string {
  const trimmed = rawId.trim();
  if (/^[a-zA-Z0-9_\-]+$/.test(trimmed) && trimmed.length >= 1 && trimmed.length <= 128) {
    return trimmed;
  }
  return `conf_${hash128Hex(trimmed || String(Date.now()))}`;
}

function buildSanitizedConfirmedRule(
  rule: ConfirmedDiscrepancyRule,
  ruleId: string,
  uid: string,
  email?: string
) {
  const sheetName = (rule.sheetName || 'DATA BI').trim().slice(0, 120) || 'DATA BI';
  const colLetter = (rule.colLetter || 'A').trim().toUpperCase().slice(0, 16) || 'A';
  const colHeader = (rule.colHeader || colLetter).trim().slice(0, 200) || colLetter;
  const colLabel = (rule.colLabel || `${colLetter} - ${colHeader}`).trim().slice(0, 220) || colLetter;
  const diagnosedCause =
    (rule.diagnosedCause || 'Chênh lệch đã xác nhận').trim().slice(0, 500) ||
    'Chênh lệch đã xác nhận';
  const suggestedRule =
    (rule.suggestedRule || 'Đã xác nhận kết quả tính toán là đúng.').trim().slice(0, 1000) ||
    'Đã xác nhận kết quả tính toán là đúng.';
  const ruleKey =
    (rule.ruleKey || `${colHeader}::${diagnosedCause}`).trim().slice(0, 300) || ruleId;
  const sourceMkh = (rule.sourceMkh || 'TOÀN HỆ THỐNG').trim().slice(0, 120) || 'TOÀN HỆ THỐNG';
  const sourceCustomerName =
    (rule.sourceCustomerName || sourceMkh).trim().slice(0, 250) || sourceMkh;
  const clientConfirmedAt = (rule.confirmedAt || new Date().toISOString()).slice(0, 64);

  return {
    id: ruleId,
    ruleKey,
    sheetName,
    colLetter,
    colHeader,
    colLabel,
    diagnosedCause,
    suggestedRule,
    sourceMkh,
    sourceCustomerName,
    clientConfirmedAt,
    confirmedByUid: uid,
    ...(email ? { confirmedByEmail: email } : {}),
  };
}

export async function getAllConfirmedRulesCloud(): Promise<ConfirmedDiscrepancyRule[]> {
  if (shouldUseLocalOnly()) {
    return getLocalConfirmedRules();
  }

  const path = 'confirmedDiscrepancyRules';
  let loaded: ConfirmedDiscrepancyRule[] = [];
  try {
    const snap = await getDocs(query(collection(db, path), limit(500)));
    loaded = snap.docs.map((d) => {
      const data = d.data() as CloudConfirmedRuleDoc;
      return {
        id: data.id ?? d.id,
        ruleKey: data.ruleKey,
        sheetName: data.sheetName,
        colLetter: data.colLetter,
        colHeader: data.colHeader,
        colLabel: data.colLabel,
        diagnosedCause: data.diagnosedCause,
        suggestedRule: data.suggestedRule,
        sourceMkh: data.sourceMkh,
        sourceCustomerName: data.sourceCustomerName,
        confirmedAt:
          data.clientConfirmedAt || timestampToIso(data.createdAt, new Date().toISOString()),
        ...(data.confirmedByEmail ? { confirmedByEmail: data.confirmedByEmail } : {}),
      };
    });
  } catch (error) {
    triggerLocalFallback(error, OperationType.LIST, path);
    return getLocalConfirmedRules();
  }

  try {
    const localRules = await getLocalConfirmedRules();
    const cloudIds = new Set(loaded.map((r) => r.id));
    if (loaded.length > 0) {
      await saveLocalConfirmedRulesBatch(loaded);
    }
    await Promise.all(
      localRules.filter((r) => !cloudIds.has(r.id)).map((r) => deleteLocalConfirmedRule(r.id))
    );
  } catch {
    // ignore local cache sync errors
  }

  return loaded.sort((a, b) => b.confirmedAt.localeCompare(a.confirmedAt));
}

export async function saveConfirmedRulesBatchCloud(
  rules: ConfirmedDiscrepancyRule[]
): Promise<{ addedCount: number; updatedCount: number }> {
  if (rules.length === 0) return { addedCount: 0, updatedCount: 0 };
  if (shouldUseLocalOnly()) {
    return saveLocalConfirmedRulesBatch(rules);
  }

  const { uid, email } = requireAuthIdentity();
  const existing = await getAllConfirmedRulesCloud();
  if (shouldUseLocalOnly()) {
    return saveLocalConfirmedRulesBatch(rules);
  }

  const existingById = new Map(existing.map((r) => [r.id, r]));
  const existingByKey = new Map(existing.map((r) => [r.ruleKey, r]));

  const dedupedToWrite = new Map<string, { rule: ConfirmedDiscrepancyRule; isUpdate: boolean }>();
  for (const r of rules) {
    const existingKeyMatch = existingByKey.get(r.ruleKey);
    const id = existingKeyMatch?.id ?? sanitizeConfirmedRuleId(r.id);
    const isUpdate = existingById.has(id);
    dedupedToWrite.set(id, { rule: { ...r, id }, isUpdate });
  }

  let addedCount = 0;
  let updatedCount = 0;
  const items = Array.from(dedupedToWrite.entries());
  const BATCH_LIMIT = 400;

  try {
    for (let i = 0; i < items.length; i += BATCH_LIMIT) {
      const slice = items.slice(i, i + BATCH_LIMIT);
      const batch = writeBatch(db);
      for (const [id, entry] of slice) {
        const ref = doc(db, 'confirmedDiscrepancyRules', id);
        const sanitized = buildSanitizedConfirmedRule(entry.rule, id, uid, email);
        if (entry.isUpdate) {
          batch.update(ref, {
            suggestedRule: sanitized.suggestedRule,
            sourceMkh: sanitized.sourceMkh,
            sourceCustomerName: sanitized.sourceCustomerName,
            clientConfirmedAt: sanitized.clientConfirmedAt,
            ...(email ? { confirmedByEmail: email } : {}),
            updatedAt: serverTimestamp(),
          });
          updatedCount++;
        } else {
          batch.set(ref, {
            ...sanitized,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
          addedCount++;
        }
      }
      await batch.commit();
    }
  } catch (error) {
    triggerLocalFallback(error, OperationType.WRITE, 'confirmedDiscrepancyRules');
    return saveLocalConfirmedRulesBatch(rules);
  }

  try {
    await saveLocalConfirmedRulesBatch(items.map(([, entry]) => entry.rule));
  } catch {
    // ignore local cache error
  }

  return { addedCount, updatedCount };
}

export async function deleteConfirmedRuleCloud(ruleId: string): Promise<void> {
  if (shouldUseLocalOnly()) {
    await deleteLocalConfirmedRule(ruleId);
    return;
  }

  requireAuthIdentity();
  const cleanId = sanitizeConfirmedRuleId(ruleId);
  const path = `confirmedDiscrepancyRules/${cleanId}`;
  try {
    await deleteDoc(doc(db, 'confirmedDiscrepancyRules', cleanId));
  } catch (error) {
    triggerLocalFallback(error, OperationType.DELETE, path);
  }

  try {
    await deleteLocalConfirmedRule(ruleId);
    if (cleanId !== ruleId) {
      await deleteLocalConfirmedRule(cleanId);
    }
  } catch {
    // ignore local cache error
  }
}

export async function exportFullBackupCloud(): Promise<BackupPayload> {
  if (shouldUseLocalOnly()) {
    return exportFullBackupLocal();
  }

  const [profiles, errorLogs, confirmedRules] = await Promise.all([
    getAllProfilesCloud(),
    getAllErrorLogsCloud(),
    getAllConfirmedRulesCloud(),
  ]);
  return {
    version: 1,
    exportedAt: new Date().toISOString(),
    profiles,
    errorLogs,
    confirmedRules,
  };
}

export async function importFullBackupCloud(
  payload: Partial<BackupPayload>,
  overwriteExisting: boolean
): Promise<{ importedProfiles: number; importedLogs: number }> {
  if (shouldUseLocalOnly()) {
    return importFullBackupLocal(payload, overwriteExisting);
  }

  const existingProfiles = await getAllProfilesCloud();
  if (shouldUseLocalOnly()) {
    return importFullBackupLocal(payload, overwriteExisting);
  }

  const existingMkhSet = new Set(existingProfiles.map((p) => p.mkh));

  const profilesToWrite = (payload.profiles ?? []).filter((p) => {
    if (!p || typeof p.mkh !== 'string' || !p.mkh.trim()) return false;
    if (!overwriteExisting && existingMkhSet.has(p.mkh)) return false;
    return true;
  });

  for (const profile of profilesToWrite) {
    await saveProfileCloud(profile);
  }

  const logsToWrite = (payload.errorLogs ?? []).filter(
    (l) => l && typeof l.id === 'string' && typeof l.mkh === 'string'
  );

  let importedLogs = 0;
  if (logsToWrite.length > 0) {
    const res = await saveErrorLogsBatchCloud(logsToWrite);
    importedLogs = res.addedCount;
  }

  const rulesToWrite = (payload.confirmedRules ?? []).filter(
    (r) => r && typeof r.id === 'string' && typeof r.diagnosedCause === 'string'
  );
  if (rulesToWrite.length > 0) {
    await saveConfirmedRulesBatchCloud(rulesToWrite);
  }

  return {
    importedProfiles: profilesToWrite.length,
    importedLogs,
  };
}

export async function syncLocalDataToCloudOnLogin(): Promise<{
  uploadedProfiles: number;
  uploadedLogs: number;
}> {
  if (shouldUseLocalOnly()) {
    return { uploadedProfiles: 0, uploadedLogs: 0 };
  }

  let alreadySynced = false;
  try {
    if (typeof localStorage !== 'undefined') {
      alreadySynced = localStorage.getItem(INITIAL_SYNC_FLAG_KEY) === '1';
    }
  } catch {
    alreadySynced = false;
  }

  if (alreadySynced) {
    return { uploadedProfiles: 0, uploadedLogs: 0 };
  }

  const [localProfiles, localLogs] = await Promise.all([
    getLocalProfiles().catch(() => [] as CustomerProfile[]),
    getLocalErrorLogs().catch(() => [] as ErrorLogEntry[]),
  ]);

  if (localProfiles.length === 0 && localLogs.length === 0) {
    try {
      if (typeof localStorage !== 'undefined') {
        localStorage.setItem(INITIAL_SYNC_FLAG_KEY, '1');
      }
    } catch {
      // ignore
    }
    return { uploadedProfiles: 0, uploadedLogs: 0 };
  }

  let uploadedProfiles = 0;
  let uploadedLogs = 0;

  let cloudMkhSet = new Set<string>();
  try {
    const snap = await getDocs(query(collection(db, 'customerProfiles'), limit(500)));
    cloudMkhSet = new Set(
      snap.docs.map((d) => (d.data() as { mkh?: string }).mkh ?? '').filter(Boolean)
    );
  } catch (error) {
    triggerLocalFallback(error, OperationType.LIST, 'customerProfiles');
    return { uploadedProfiles: 0, uploadedLogs: 0 };
  }

  for (const localProfile of localProfiles) {
    if (!localProfile?.mkh?.trim()) continue;
    if (cloudMkhSet.has(localProfile.mkh)) continue;
    await saveProfileCloud(localProfile);
    if (shouldUseLocalOnly()) {
      return { uploadedProfiles, uploadedLogs };
    }
    uploadedProfiles++;
  }

  if (localLogs.length > 0 && !shouldUseLocalOnly()) {
    const logRes = await saveErrorLogsBatchCloud(localLogs);
    if (!shouldUseLocalOnly()) {
      uploadedLogs = logRes.addedCount;
    }
  }

  if (!shouldUseLocalOnly()) {
    try {
      if (typeof localStorage !== 'undefined') {
        localStorage.setItem(INITIAL_SYNC_FLAG_KEY, '1');
      }
    } catch {
      // ignore
    }
  }

  return { uploadedProfiles, uploadedLogs };
}
