/**
 * Safely parses any date/time input into a valid Date object or null.
 * Handles ISO strings, full date-times, date-only strings ("2026-12-05"),
 * timestamp numbers, and times ("10:00 AM", "14:00") by attaching today's date.
 */
export function parseSafeDate(input: unknown): Date | null {
  if (!input) return null;
  if (input instanceof Date) {
    return isNaN(input.getTime()) ? null : input;
  }
  if (typeof input !== 'string' && typeof input !== 'number') {
    return null;
  }

  const str = String(input).trim();
  if (!str) return null;

  // Date-only ISO string ("2026-12-02") -> construct in local timezone to avoid UTC day-shift
  const dateOnlyMatch = str.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (dateOnlyMatch) {
    const d = new Date(
      parseInt(dateOnlyMatch[1], 10),
      parseInt(dateOnlyMatch[2], 10) - 1,
      parseInt(dateOnlyMatch[3], 10)
    );
    return isNaN(d.getTime()) ? null : d;
  }

  // Try standard parsing
  const d = new Date(str);
  if (!isNaN(d.getTime())) {
    return d;
  }

  // If input is purely a time like "10:00", "10:00 AM", "01:00 PM", "14:30:00"
  const timeMatch = str.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
  if (timeMatch) {
    let hours = parseInt(timeMatch[1], 10);
    const minutes = parseInt(timeMatch[2], 10);
    const seconds = timeMatch[3] ? parseInt(timeMatch[3], 10) : 0;
    const meridiem = timeMatch[4]?.toUpperCase();

    if (meridiem === 'PM' && hours < 12) hours += 12;
    if (meridiem === 'AM' && hours === 12) hours = 0;

    const today = new Date();
    today.setHours(hours, minutes, seconds, 0);
    return today;
  }

  return null;
}

/**
 * Combines separate date ("2026-12-05") and time ("10:00 AM" or "10:00") into a clean ISO string.
 * Preserves existing ISO date-time strings if passed in either parameter.
 */
export function combineDateAndTime(dateStr?: string, timeStr?: string): string {
  if (!dateStr && !timeStr) {
    return new Date(Date.now() + 86400000 * 14).toISOString();
  }

  // If timeStr is already a full ISO date-time string, preserve it
  if (timeStr && /^\d{4}-\d{2}-\d{2}T/.test(timeStr.trim())) {
    const d = new Date(timeStr.trim());
    if (!isNaN(d.getTime())) return d.toISOString();
  }

  // If dateStr already includes time ('T' or full date-time)
  if (dateStr && dateStr.includes('T')) {
    const d = new Date(dateStr.trim());
    if (!isNaN(d.getTime())) return d.toISOString();
  }

  let hours = 10;
  let minutes = 0;
  if (timeStr) {
    const cleanTime = timeStr.trim();
    const match = cleanTime.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$/i);
    if (match) {
      hours = parseInt(match[1], 10);
      minutes = parseInt(match[2], 10);
      const meridiem = match[3]?.toUpperCase();
      if (meridiem === 'PM' && hours < 12) hours += 12;
      if (meridiem === 'AM' && hours === 12) hours = 0;
    }
  }

  if (dateStr) {
    const parts = dateStr.trim().split('-').map(Number);
    if (parts.length === 3 && parts[0] && parts[1] && parts[2]) {
      const d = new Date(parts[0], parts[1] - 1, parts[2], hours, minutes, 0);
      if (!isNaN(d.getTime())) return d.toISOString();
    }
  }

  const candidate = `${dateStr || toLocalDateString(new Date())} ${timeStr || ''}`.trim();
  const parsed = new Date(candidate);
  if (!isNaN(parsed.getTime())) return parsed.toISOString();

  return new Date().toISOString();
}

/**
 * Formats an ISO string or Date into local YYYY-MM-DD for <input type="date"> and VenueBooking.date.
 */
export function toLocalDateString(input: unknown, fallback: string = ''): string {
  if (!input) return fallback;
  const d = parseSafeDate(input);
  if (!d) return fallback;
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

/**
 * Formats an ISO string or Date into local 24h HH:mm for VenueBooking startTime/endTime.
 */
export function toLocalTime24(input: unknown, fallback: string = '10:00'): string {
  if (!input) return fallback;
  if (typeof input === 'string' && /^\d{2}:\d{2}$/.test(input.trim())) {
    return input.trim();
  }
  const d = parseSafeDate(input);
  if (!d) return fallback;
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  return `${hh}:${mm}`;
}

/**
 * Formats an ISO date string or Date to a human-readable date.
 * e.g. "2026-12-05T09:00:00Z" → "Sat, 5 Dec 2026"
 * Safe against invalid time values, null, undefined, and non-ISO strings.
 */
export function formatDate(iso: unknown, fallback: string = 'Date TBD'): string {
  if (!iso) return fallback;
  const d = parseSafeDate(iso);
  if (!d) return typeof iso === 'string' && iso.trim() ? iso : fallback;

  try {
    return new Intl.DateTimeFormat('en-IN', {
      weekday: 'short',
      day: 'numeric',
      month: 'short',
      year: 'numeric',
    }).format(d);
  } catch {
    return fallback;
  }
}

/**
 * Formats an ISO date string to a time.
 * e.g. "2026-12-05T09:00:00Z" → "2:30 PM"
 * Safe against invalid time values and already-formatted time strings.
 */
export function formatTime(iso: unknown, fallback: string = 'Time TBD'): string {
  if (!iso) return fallback;
  if (typeof iso === 'string') {
    const trimmed = iso.trim();
    if (/^\d{1,2}:\d{2}\s*(AM|PM)$/i.test(trimmed)) {
      return trimmed;
    }
  }

  const d = parseSafeDate(iso);
  if (!d) return typeof iso === 'string' && iso.trim() ? iso : fallback;

  try {
    return new Intl.DateTimeFormat('en-IN', {
      hour: 'numeric',
      minute: '2-digit',
      hour12: true,
    }).format(d);
  } catch {
    return fallback;
  }
}

/**
 * Formats both date and time.
 * e.g. "5 Dec 2026, 2:30 PM"
 * Safe against invalid time values.
 */
export function formatDateTime(iso: unknown, fallback: string = 'TBD'): string {
  if (!iso) return fallback;
  const d = parseSafeDate(iso);
  if (!d) return typeof iso === 'string' && iso.trim() ? iso : fallback;

  try {
    return new Intl.DateTimeFormat('en-IN', {
      day: 'numeric',
      month: 'short',
      year: 'numeric',
      hour: 'numeric',
      minute: '2-digit',
      hour12: true,
    }).format(d);
  } catch {
    return fallback;
  }
}

/**
 * Returns a relative time string.
 * e.g. "3 days ago", "in 5 hours"
 * Safe against invalid time values.
 */
export function timeAgo(iso: unknown, fallback: string = 'recently'): string {
  if (!iso) return fallback;
  const d = parseSafeDate(iso);
  if (!d) return fallback;

  const diff = Date.now() - d.getTime();
  const abs = Math.abs(diff);
  const future = diff < 0;
  const prefix = future ? 'in ' : '';
  const suffix = future ? '' : ' ago';

  if (abs < 60_000) return 'just now';
  if (abs < 3_600_000) {
    const m = Math.floor(abs / 60_000);
    return `${prefix}${m} ${m === 1 ? 'minute' : 'minutes'}${suffix}`;
  }
  if (abs < 86_400_000) {
    const h = Math.floor(abs / 3_600_000);
    return `${prefix}${h} ${h === 1 ? 'hour' : 'hours'}${suffix}`;
  }
  const days = Math.floor(abs / 86_400_000);
  if (days < 30) return `${prefix}${days} ${days === 1 ? 'day' : 'days'}${suffix}`;
  const mo = Math.floor(days / 30);
  if (mo < 12) return `${prefix}${mo} ${mo === 1 ? 'month' : 'months'}${suffix}`;
  const y = Math.floor(mo / 12);
  return `${prefix}${y} ${y === 1 ? 'year' : 'years'}${suffix}`;
}

/**
 * Returns today's date in a friendly format.
 * e.g. "Friday, 20 November 2026"
 */
export function todayFriendly(): string {
  try {
    return new Intl.DateTimeFormat('en-IN', {
      weekday: 'long',
      day: 'numeric',
      month: 'long',
      year: 'numeric',
    }).format(new Date());
  } catch {
    return new Date().toLocaleDateString();
  }
}

/**
 * Returns the first name of a full name string.
 */
export function firstName(fullName: string): string {
  return fullName.split(' ')[0] ?? fullName;
}

/**
 * Clamps a number between min and max.
 */
export function clamp(value: number, min: number, max: number): number {
  return Math.min(Math.max(value, min), max);
}

/**
 * Returns the fill percentage for capacity bars.
 */
export function capacityPercent(registered: number, max: number): number {
  if (max <= 0) return 0;
  return clamp(Math.round((registered / max) * 100), 0, 100);
}
