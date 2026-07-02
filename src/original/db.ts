// ══════════════════════════════════════════════════════════════════════════════
// DATABASE — دیتابیس محلی با Dexie (IndexedDB)
// ══════════════════════════════════════════════════════════════════════════════

import Dexie, { type Table } from "dexie";

export interface DBStore {
  key: string;
  value: string;
}

class BankDB extends Dexie {
  stores!: Table<DBStore, string>;

  constructor() {
    super("BankAppDB");
    this.version(1).stores({
      stores: "key",
    });
  }
}

export const db = new BankDB();

/**
 * خواندن داده از دیتابیس — اگر نبود از localStorage بخوان (مهاجرت)
 */
export async function dbLoad<T>(key: string, defaultValue: T): Promise<T> {
  try {
    const record = await db.stores.get(key);
    if (record) {
      return JSON.parse(record.value) as T;
    }
    // مهاجرت از localStorage
    const raw = localStorage.getItem(key);
    if (raw) {
      const parsed = JSON.parse(raw) as T;
      // ذخیره در IndexedDB برای دفعات بعدی
      await db.stores.put({ key, value: raw });
      return parsed;
    }
  } catch (e) {
    console.warn(`dbLoad error for ${key}:`, e);
  }
  return defaultValue;
}

/**
 * ذخیره داده در دیتابیس + localStorage (سازگاری)
 */
export async function dbSave<T>(key: string, data: T): Promise<void> {
  try {
    const json = JSON.stringify(data);
    await db.stores.put({ key, value: json });
    // همچنان در localStorage هم ذخیره کن (سازگاری با بخش‌هایی که هنوز sync هستند)
    try { localStorage.setItem(key, json); } catch { /* full */ }
  } catch (e) {
    console.warn(`dbSave error for ${key}:`, e);
    // fallback
    try { localStorage.setItem(key, JSON.stringify(data)); } catch { /* full */ }
  }
}

/**
 * حذف همه داده‌ها از دیتابیس
 */
export async function dbClearAll(): Promise<void> {
  try {
    await db.stores.clear();
    localStorage.clear();
  } catch (e) {
    console.warn("dbClearAll error:", e);
    localStorage.clear();
  }
}

/**
 * صادرات تمام داده‌های دیتابیس
 */
export async function dbExportAll(): Promise<Record<string, unknown>> {
  const allData: Record<string, unknown> = {};
  try {
    const records = await db.stores.toArray();
    records.forEach((r) => {
      try { allData[r.key] = JSON.parse(r.value); } catch { allData[r.key] = r.value; }
    });
  } catch (e) {
    console.warn("dbExportAll error:", e);
  }
  return allData;
}

/**
 * واردات داده‌ها به دیتابیس
 */
export async function dbImportAll(data: Record<string, unknown>): Promise<void> {
  try {
    const entries = Object.entries(data).map(([key, value]) => ({
      key,
      value: JSON.stringify(value),
    }));
    await db.stores.bulkPut(entries);
    // sync to localStorage
    entries.forEach((e) => {
      try { localStorage.setItem(e.key, e.value); } catch { /* full */ }
    });
  } catch (e) {
    console.warn("dbImportAll error:", e);
  }
}

/**
 * مهاجرت کامل از localStorage به IndexedDB
 */
export async function migrateFromLocalStorage(): Promise<void> {
  const keys = [
    "bank_fund_v1", "bank_daily_v1", "bank_cheque_v1",
    "bank_safte_v1", "bank_safte_types_v1", "bank_settings_v1",
    "bank_bonds_v1", "bank_accounting_v1", "bank_cards_v1",
    "bank_acc250_v1", "bank_acc_cheque_v1", "bank_acc_cheque_img_v1",
    "bank_sibaei_v1",
  ];

  for (const key of keys) {
    const raw = localStorage.getItem(key);
    if (raw) {
      const existing = await db.stores.get(key);
      if (!existing) {
        await db.stores.put({ key, value: raw });
      }
    }
  }
}
