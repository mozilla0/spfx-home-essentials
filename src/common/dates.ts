/** Zweistellig mit führender Null (ohne String.padStart, wegen des SPFx-Zielniveaus). */
export function pad2(n: number): string {
  return n < 10 ? `0${n}` : String(n);
}

export function startOfDay(date: Date): Date {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

export function addDays(date: Date, days: number): Date {
  const d = new Date(date.getTime());
  d.setDate(d.getDate() + days);
  return d;
}

export function daysBetween(from: Date, to: Date): number {
  return Math.round((startOfDay(to).getTime() - startOfDay(from).getTime()) / 86400000);
}

export function formatTime(date: Date, locale: string): string {
  return date.toLocaleTimeString(locale, { hour: '2-digit', minute: '2-digit' });
}

export function formatShortDate(date: Date, locale: string): string {
  return date.toLocaleDateString(locale, { weekday: 'short', day: 'numeric', month: 'short' });
}

export function formatLongDate(date: Date, locale: string): string {
  return date.toLocaleDateString(locale, { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
}

/** Microsoft Graph liefert ohne Prefer-Header UTC-Zeiten ohne «Z». */
export function parseGraphUtc(value: string | undefined): Date | undefined {
  if (!value) {
    return undefined;
  }
  const withZone = /[zZ]|[+-]\d\d:\d\d$/.test(value) ? value : `${value}Z`;
  const date = new Date(withZone);
  return isNaN(date.getTime()) ? undefined : date;
}

/** Nimmt nur den Datumsteil (für Fälligkeiten und Geburtstage, die zeitzonenunabhängig gemeint sind). */
export function parseDateOnly(value: string | undefined): Date | undefined {
  const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value || '');
  if (!match) {
    return undefined;
  }
  return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
}

export interface IRelativeDayLabels {
  today: string;
  tomorrow: string;
  yesterday: string;
}

export function relativeDayLabel(date: Date, now: Date, locale: string, labels: IRelativeDayLabels): string {
  const diff = daysBetween(now, date);
  if (diff === 0) {
    return labels.today;
  }
  if (diff === 1) {
    return labels.tomorrow;
  }
  if (diff === -1) {
    return labels.yesterday;
  }
  return formatShortDate(date, locale);
}
