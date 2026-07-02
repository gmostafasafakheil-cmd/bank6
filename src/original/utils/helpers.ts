// ══════════════════════════════════════════════════════════════════════════════
// HELPERS — توابع کمکی
// ══════════════════════════════════════════════════════════════════════════════

/**
 * فرمت کردن عدد به فارسی با جداکننده هزارگان
 */
export function fmtR(num: number): string {
  if (!num && num !== 0) return "";
  return num.toLocaleString("fa-IR");
}

/**
 * تبدیل رشته به عدد (با پشتیبانی از اعداد فارسی)
 */
export function toN(val: string | number | undefined | null): number {
  if (val === undefined || val === null || val === "") return 0;
  if (typeof val === "number") return val;
  // تبدیل اعداد فارسی به انگلیسی
  const normalized = String(val)
    .replace(/[۰-۹]/g, (d) => String("۰۱۲۳۴۵۶۷۸۹".indexOf(d)))
    .replace(/[٠-٩]/g, (d) => String("٠١٢٣٤٥٦٧٨٩".indexOf(d)))
    .replace(/[,،٬]/g, "");
  return Number(normalized) || 0;
}

/**
 * تاریخ امروز به شمسی
 */
export function todayStr(): string {
  return new Date().toLocaleDateString("fa-IR");
}

import { dbSave } from "../db";

/**
 * بارگذاری داده از localStorage (sync — برای رندر اولیه)
 * داده‌ها از IndexedDB هم sync می‌شوند (مهاجرت خودکار)
 */
export function load<T>(key: string, defaultValue: T): T {
  try {
    const raw = localStorage.getItem(key);
    if (raw) {
      return JSON.parse(raw) as T;
    }
  } catch (e) {
    console.warn(`Error loading ${key}:`, e);
  }
  return defaultValue;
}

/**
 * ذخیره داده — هم در localStorage (sync) و هم در IndexedDB (async)
 */
export function save<T>(key: string, data: T): void {
  try {
    localStorage.setItem(key, JSON.stringify(data));
  } catch (e) {
    console.warn(`Error saving to localStorage ${key}:`, e);
  }
  // async ذخیره در IndexedDB
  dbSave(key, data).catch(() => {});
}
