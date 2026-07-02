// ══════════════════════════════════════════════════════════════════════════════
// FUND DEFAULTS — پیش‌فرض‌های صندوق
// ══════════════════════════════════════════════════════════════════════════════

import type { FundData, DailyData, NoteRow } from "../types";
import { toN } from "../utils/helpers";

// کلیدهای ذخیره‌سازی
export const STORAGE_KEY = "bank_fund_v1";
export const DAILY_KEY = "bank_daily_v1";

// اسکناس‌های عادی (سالم و فرسوده)
const NOTES = [
  { name: "۵,۰۰۰ ریالی", value: 5000 },
  { name: "۱۰,۰۰۰ ریالی", value: 10000 },
  { name: "۲۰,۰۰۰ ریالی", value: 20000 },
  { name: "۵۰,۰۰۰ ریالی", value: 50000 },
  { name: "۱۰۰,۰۰۰ ریالی", value: 100000 },
];

// ایران‌چک‌ها
const IRAN_CHECKS = [
  { name: "۵۰۰,۰۰۰ ریالی", value: 500000 },
  { name: "۱,۰۰۰,۰۰۰ ریالی", value: 1000000 },
  { name: "۲,۰۰۰,۰۰۰ ریالی", value: 2000000 },
  { name: "۵,۰۰۰,۰۰۰ ریالی", value: 5000000 },
  { name: "۱۰,۰۰۰,۰۰۰ ریالی", value: 10000000 },
];

// ترکیب اسکناس‌های عادی و ایران‌چک برای بخش فرسوده
const WORN_NOTES = [...NOTES, ...IRAN_CHECKS];

/**
 * ایجاد ردیف خالی برای هر نوع اسکناس
 */
function createRows(items: { name: string; value: number }[]): NoteRow[] {
  return items.map((item) => ({
    name: item.name,
    value: item.value,
    bundles: "",
    count: "",
  }));
}

/**
 * داده پیش‌فرض صندوق
 */
export function defData(): FundData {
  return {
    healthy: createRows(NOTES),
    iran: createRows(IRAN_CHECKS),
    worn: createRows(WORN_NOTES),
    torn: { rial: "" },
    nickel: { rial: "" },
  };
}

/**
 * داده پیش‌فرض تراز روزانه
 */
export function defDaily(): DailyData {
  return {
    received: "",
    paid: "",
  };
}

function normalizeRows(defaultRows: NoteRow[], rows?: NoteRow[]): NoteRow[] {
  return defaultRows.map((def) => {
    const found = rows?.find((r) => r.value === def.value || r.name === def.name);
    return found
      ? { ...def, bundles: found.bundles ?? "", count: found.count ?? "" }
      : { ...def };
  });
}

export function normalizeFundData(data?: FundData | null): FundData {
  const defaults = defData();
  if (!data) return defaults;
  return {
    healthy: normalizeRows(defaults.healthy, data.healthy),
    iran: normalizeRows(defaults.iran, data.iran),
    worn: normalizeRows(defaults.worn, data.worn),
    torn: { rial: data.torn?.rial ?? "" },
    nickel: { rial: data.nickel?.rial ?? "" },
  };
}

/**
 * مراحل ویزارد ورود اطلاعات
 */
export const STEPS: {
  id: string;
  title: string;
  icon: string;
  type: "daily" | "table" | "single";
}[] = [
  { id: "daily", title: "تراز روزانه", icon: "📅", type: "daily" },
  { id: "healthy", title: "اسکناس‌های سالم", icon: "✅", type: "table" },
  { id: "iran", title: "ایران چک", icon: "🏷️", type: "table" },
  { id: "worn", title: "اسکناس‌های فرسوده", icon: "🔴", type: "table" },
  { id: "torn", title: "اسکناس‌های تکیه و ناقص", icon: "⚠️", type: "single" },
  { id: "nickel", title: "نیکل", icon: "🪙", type: "single" },
];

/**
 * محاسبه تعداد برگ و ارزش ریالی یک ردیف
 * - هر بسته = ۱۰۰ برگ
 * - تعداد کل برگه = (تعداد بسته × ۱۰۰) + تعداد اسکناس تکی
 * - ارزش ریالی = تعداد کل برگه × ارزش واحد
 */
export function calcRow(row: NoteRow): { sheets: number; rv: number } {
  const bundles = toN(row.bundles);
  const count = toN(row.count);
  const sheets = bundles * 100 + count;
  const rv = sheets * row.value;
  return { sheets, rv };
}

/**
 * جمع کل ارزش ریالی یک بخش (آرایه‌ای از ردیف‌ها)
 */
export function secTotal(rows: NoteRow[]): number {
  return rows.reduce((sum, row) => {
    const { rv } = calcRow(row);
    return sum + rv;
  }, 0);
}
