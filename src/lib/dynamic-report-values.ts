import type { ReportValue } from "./dynamic-report-plan.ts";

export function reportNumber(value: ReportValue | undefined): number | null {
  if (typeof value === "number") return Number.isFinite(value) ? value : null;
  if (typeof value !== "string" || !value.trim()) return null;
  const text = value
    .trim()
    .replace(/^[$\u00a3\u20ac]\s*/, "")
    .replace(/%$/, "");
  if (!/^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$|^[+-]?\.\d+$/.test(text)) return null;
  const number = Number(text.replace(/,/g, ""));
  return Number.isFinite(number) ? number : null;
}
