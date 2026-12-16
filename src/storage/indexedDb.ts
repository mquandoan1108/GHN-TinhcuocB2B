import type {
  BackupPayload,
  ConfirmedDiscrepancyRule,
  CustomerProfile,
  ErrorLogEntry,
} from '../types/domain';

const DB_NAME = 'doi_soat_bang_ke_db';
const DB_VERSION = 2;
const STORE_PROFILES = 'profiles';
const STORE_ERROR_LOGS = 'errorLogs';
const STORE_CONFIRMED_RULES = 'confirmedRules';

function openDatabase(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_PROFILES)) {
        db.createObjectStore(STORE_PROFILES, { keyPath: 'mkh' });
      }
      if (!db.objectStoreNames.contains(STORE_ERROR_LOGS)) {
        db.createObjectStore(STORE_ERROR_LOGS, { keyPath: 'id' });
      }
      if (!db.objectStoreNames.contains(STORE_CONFIRMED_RULES)) {
        db.createObjectStore(STORE_CONFIRMED_RULES, { keyPath: 'id' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error('Không thể mở IndexedDB'));
  });
}

async function withStore<T>(
  storeName: string,
  mode: IDBTransactionMode,
  action: (store: IDBObjectStore) => IDBRequest<T>
): Promise<T> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, mode);
    const store = tx.objectStore(storeName);
    const req = action(store);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error ?? new Error('Lỗi thao tác IndexedDB'));
    tx.oncomplete = () => db.close();
    tx.onerror = () => {
      db.close();
      reject(tx.error ?? new Error('Giao dịch IndexedDB thất bại'));
    };
  });
}

export async function getAllProfiles(): Promise<CustomerProfile[]> {
  const list = await withStore<CustomerProfile[]>(STORE_PROFILES, 'readonly', (s) => s.getAll());
  return list.sort((a, b) => a.mkh.localeCompare(b.mkh, 'vi'));
}

export async function getProfileByMkh(mkh: string): Promise<CustomerProfile | undefined> {
  return withStore<CustomerProfile | undefined>(STORE_PROFILES, 'readonly', (s) => s.get(mkh));
}

export async function saveProfile(profile: CustomerProfile): Promise<void> {
  await withStore(STORE_PROFILES, 'readwrite', (s) => s.put(profile));
}

export async function renameProfile(mkh: string, newName: string): Promise<CustomerProfile | null> {
  const existing = await getProfileByMkh(mkh);
  if (!existing) return null;
  const updated: CustomerProfile = {
    ...existing,
    customerName: newName.trim(),
    updatedAt: new Date().toISOString(),
  };
  await saveProfile(updated);
  return updated;
}

export async function deleteProfile(mkh: string): Promise<void> {
  await withStore(STORE_PROFILES, 'readwrite', (s) => s.delete(mkh));
}

export async function getAllErrorLogs(): Promise<ErrorLogEntry[]> {
  const list = await withStore<ErrorLogEntry[]>(STORE_ERROR_LOGS, 'readonly', (s) => s.getAll());
  return list.sort((a, b) => b.createdAt.localeCompare(a.createdAt));
}

export async function saveErrorLog(entry: ErrorLogEntry): Promise<void> {
  await withStore(STORE_ERROR_LOGS, 'readwrite', (s) => s.put(entry));
}

export async function saveErrorLogsBatch(
  entries: ErrorLogEntry[]
): Promise<{ addedCount: number; skippedDuplicates: number }> {
  if (entries.length === 0) return { addedCount: 0, skippedDuplicates: 0 };

  const existing = await getAllErrorLogs();
  const existingKeys = new Set(
    existing.map(
      (e) =>
        `${e.mkh.trim().toLowerCase()}::${e.sheetName.trim().toLowerCase()}::${e.cellOrColumn.trim().toLowerCase()}::${e.reasonOrRule.trim().toLowerCase()}`
    )
  );

  const toWrite: ErrorLogEntry[] = [];
  let skippedDuplicates = 0;

  for (const entry of entries) {
    const key = `${entry.mkh.trim().toLowerCase()}::${entry.sheetName.trim().toLowerCase()}::${entry.cellOrColumn.trim().toLowerCase()}::${entry.reasonOrRule.trim().toLowerCase()}`;
    if (existingKeys.has(key)) {
      skippedDuplicates++;
      continue;
    }
    existingKeys.add(key);
    toWrite.push(entry);
  }

  if (toWrite.length === 0) {
    return { addedCount: 0, skippedDuplicates };
  }

  const db = await openDatabase();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_ERROR_LOGS, 'readwrite');
    const store = tx.objectStore(STORE_ERROR_LOGS);
    for (const item of toWrite) {
      store.put(item);
    }
    tx.oncomplete = () => {
      db.close();
      resolve();
    };
    tx.onerror = () => {
      db.close();
      reject(tx.error ?? new Error('Không thể lưu hàng loạt vào nhật ký sai sót'));
    };
  });

  return { addedCount: toWrite.length, skippedDuplicates };
}

const GLOBAL_DASH_ZERO_RULE_SEED_KEY = 'dsbk_seeded_global_rule_dash_zero_v1';
const GLOBAL_MAX_ROWS_RULE_SEED_KEY = 'dsbk_seeded_global_rule_max_rows_v1';

export async function ensureDefaultGlobalRules(): Promise<void> {
  const entriesToSeed: ErrorLogEntry[] = [];
  const nowIso = new Date().toISOString();

  let needDashZero = true;
  let needMaxRows = true;
  try {
    if (typeof localStorage !== 'undefined') {
      needDashZero = !localStorage.getItem(GLOBAL_DASH_ZERO_RULE_SEED_KEY);
      needMaxRows = !localStorage.getItem(GLOBAL_MAX_ROWS_RULE_SEED_KEY);
    }
  } catch {
    // ignore storage access issues
  }

  if (needDashZero) {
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

  if (needMaxRows) {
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
    await saveErrorLogsBatch(entriesToSeed);
  }

  try {
    if (typeof localStorage !== 'undefined') {
      if (needDashZero) localStorage.setItem(GLOBAL_DASH_ZERO_RULE_SEED_KEY, '1');
      if (needMaxRows) localStorage.setItem(GLOBAL_MAX_ROWS_RULE_SEED_KEY, '1');
    }
  } catch {
    // ignore storage access issues
  }
}

export async function deleteErrorLog(id: string): Promise<void> {
  await withStore(STORE_ERROR_LOGS, 'readwrite', (s) => s.delete(id));
}

export async function getAllConfirmedRules(): Promise<ConfirmedDiscrepancyRule[]> {
  const list = await withStore<ConfirmedDiscrepancyRule[]>(
    STORE_CONFIRMED_RULES,
    'readonly',
    (s) => s.getAll()
  );
  return list.sort((a, b) => b.confirmedAt.localeCompare(a.confirmedAt));
}

export async function saveConfirmedRulesBatch(
  rules: ConfirmedDiscrepancyRule[]
): Promise<{ addedCount: number; updatedCount: number }> {
  if (rules.length === 0) return { addedCount: 0, updatedCount: 0 };

  const existing = await getAllConfirmedRules();
  const existingById = new Map(existing.map((r) => [r.id, r]));
  const existingByKey = new Map(existing.map((r) => [r.ruleKey, r]));

  const toWrite: ConfirmedDiscrepancyRule[] = [];
  let addedCount = 0;
  let updatedCount = 0;

  for (const r of rules) {
    const matchByKey = existingByKey.get(r.ruleKey);
    const id = matchByKey?.id ?? r.id;
    if (existingById.has(id)) {
      updatedCount++;
    } else {
      addedCount++;
    }
    toWrite.push({ ...r, id });
  }

  const db = await openDatabase();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_CONFIRMED_RULES, 'readwrite');
    const store = tx.objectStore(STORE_CONFIRMED_RULES);
    for (const item of toWrite) {
      store.put(item);
    }
    tx.oncomplete = () => {
      db.close();
      resolve();
    };
    tx.onerror = () => {
      db.close();
      reject(tx.error ?? new Error('Không thể lưu quy tắc xác nhận vào IndexedDB'));
    };
  });

  return { addedCount, updatedCount };
}

export async function deleteConfirmedRule(ruleId: string): Promise<void> {
  await withStore(STORE_CONFIRMED_RULES, 'readwrite', (s) => s.delete(ruleId));
}

export async function exportFullBackup(): Promise<BackupPayload> {
  const [profiles, errorLogs, confirmedRules] = await Promise.all([
    getAllProfiles(),
    getAllErrorLogs(),
    getAllConfirmedRules(),
  ]);
  return {
    version: 1,
    exportedAt: new Date().toISOString(),
    profiles,
    errorLogs,
    confirmedRules,
  };
}

export async function importFullBackup(
  payload: Partial<BackupPayload>,
  overwriteExisting: boolean
): Promise<{ importedProfiles: number; importedLogs: number }> {
  const db = await openDatabase();
  const existingProfiles = await getAllProfiles();
  const existingMkhSet = new Set(existingProfiles.map((p) => p.mkh));

  const profilesToWrite = (payload.profiles ?? []).filter((p) => {
    if (!p || typeof p.mkh !== 'string' || !p.mkh.trim()) return false;
    if (!overwriteExisting && existingMkhSet.has(p.mkh)) return false;
    return true;
  });

  const logsToWrite = (payload.errorLogs ?? []).filter(
    (l) => l && typeof l.id === 'string' && typeof l.mkh === 'string'
  );

  const rulesToWrite = (payload.confirmedRules ?? []).filter(
    (r) => r && typeof r.id === 'string' && typeof r.diagnosedCause === 'string'
  );

  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(
      [STORE_PROFILES, STORE_ERROR_LOGS, STORE_CONFIRMED_RULES],
      'readwrite'
    );
    const pStore = tx.objectStore(STORE_PROFILES);
    const lStore = tx.objectStore(STORE_ERROR_LOGS);
    const rStore = tx.objectStore(STORE_CONFIRMED_RULES);

    for (const p of profilesToWrite) {
      pStore.put(p);
    }
    for (const l of logsToWrite) {
      lStore.put(l);
    }
    for (const r of rulesToWrite) {
      rStore.put(r);
    }

    tx.oncomplete = () => {
      db.close();
      resolve();
    };
    tx.onerror = () => {
      db.close();
      reject(tx.error ?? new Error('Không thể nhập dữ liệu sao lưu'));
    };
  });

  return {
    importedProfiles: profilesToWrite.length,
    importedLogs: logsToWrite.length,
  };
}
