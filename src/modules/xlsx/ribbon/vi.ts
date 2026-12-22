import { VI_STRINGS } from "@/modules/xlsx/ribbon/viStrings";

/**
 * Looks up a Vietnamese string taken from GenOffice Sheets' own `vi` pack.
 * `fallback` keeps the UI readable if a key is ever missing.
 */
export function t(
  key: string,
  fallback?: string,
  vars?: Record<string, string | number>
): string {
  let text = VI_STRINGS[key] ?? fallback ?? key;
  if (vars) {
    for (const [name, value] of Object.entries(vars)) {
      text = text.replaceAll(`{${name}}`, String(value));
    }
  }
  return text;
}
