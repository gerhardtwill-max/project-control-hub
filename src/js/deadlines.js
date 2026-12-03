// Deadline calculator. Fixed rules only: no AI is involved in any date produced here.
// All dates are plain calendar dates in "YYYY-MM-DD" form, handled in UTC to avoid time-zone drift.

// England and Wales bank holidays (gov.uk). Users can add or remove dates in Settings.
export const DEFAULT_BANK_HOLIDAYS = [
  // 2025
  "2025-01-01", "2025-04-18", "2025-04-21", "2025-05-05", "2025-05-26", "2025-08-25", "2025-12-25", "2025-12-26",
  // 2026
  "2026-01-01", "2026-04-03", "2026-04-06", "2026-05-04", "2026-05-25", "2026-08-31", "2026-12-25", "2026-12-28",
  // 2027
  "2027-01-01", "2027-03-26", "2027-03-29", "2027-05-03", "2027-05-31", "2027-08-30", "2027-12-27", "2027-12-28",
  // 2028
  "2028-01-03", "2028-04-14", "2028-04-17", "2028-05-01", "2028-05-29", "2028-08-28", "2028-12-25", "2028-12-26",
  // 2029
  "2029-01-01", "2029-03-30", "2029-04-02", "2029-05-07", "2029-05-28", "2029-08-27", "2029-12-25", "2029-12-26",
];

const DAY_MS = 86400000;
const WEEKDAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

export function parseDate(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s || ""))) return null;
  const [y, m, d] = s.split("-").map(Number);
  const t = Date.UTC(y, m - 1, d);
  const back = new Date(t);
  if (back.getUTCFullYear() !== y || back.getUTCMonth() !== m - 1 || back.getUTCDate() !== d) return null;
  return t;
}

export function formatISO(t) {
  return new Date(t).toISOString().slice(0, 10);
}

export function formatLong(t) {
  const d = new Date(t);
  return `${WEEKDAYS[d.getUTCDay()]} ${d.getUTCDate()} ${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}`;
}

function isWeekend(t) {
  const wd = new Date(t).getUTCDay();
  return wd === 0 || wd === 6;
}

// Christmas Day and Good Friday are excluded under the Construction Act even where they are not on the list.
function isExcludedHoliday(t, holidays) {
  const iso = formatISO(t);
  if (holidays.has(iso)) return true;
  return iso.slice(5) === "12-25";
}

function countsAsDay(t, dayCount, holidays) {
  if (dayCount === "calendar") return true;
  if (dayCount === "excluding_bank_holidays") return !isExcludedHoliday(t, holidays);
  if (dayCount === "working") return !isWeekend(t) && !isExcludedHoliday(t, holidays);
  return true;
}

function addMonths(t, n) {
  const d = new Date(t);
  const y = d.getUTCFullYear(), m = d.getUTCMonth() + n, day = d.getUTCDate();
  const lastDay = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
  return Date.UTC(y, m, Math.min(day, lastDay));
}

const DAY_COUNT_WORDS = {
  calendar: "calendar days",
  excluding_bank_holidays: "days, not counting Christmas Day, Good Friday or bank holidays",
  working: "working days (not weekends or bank holidays)",
};

/**
 * Calculate a deadline.
 * @param {object} p
 * @param {string} p.triggerDate   "YYYY-MM-DD": the date the period runs from (or counts back from)
 * @param {object} p.period        { type: "fixed"|"asap"|"none", value, unit: "days"|"weeks"|"months",
 *                                   dayCount: "calendar"|"excluding_bank_holidays"|"working", direction: "after"|"before" }
 * @param {string[]} [p.holidays]  ISO dates to treat as bank holidays
 * @returns {{ status: "date"|"asap"|"none"|"error", date?: string, long?: string, steps: string[] }}
 */
export function calculateDeadline({ triggerDate, period, holidays = DEFAULT_BANK_HOLIDAYS }) {
  const steps = [];
  const hols = new Set(holidays);
  if (!period || period.type === "none") {
    return { status: "none", steps: ["The contract sets no period for this step."] };
  }
  if (period.type === "asap") {
    const t0 = parseDate(triggerDate);
    steps.push("The contract requires this as soon as possible (no fixed number of days).");
    if (t0 != null) steps.push(`Treat it as due now: the trigger was ${formatLong(t0)}.`);
    return { status: "asap", steps };
  }
  const start = parseDate(triggerDate);
  const value = Number(period.value);
  const unit = period.unit || "days";
  const dayCount = period.dayCount || "calendar";
  const direction = period.direction === "before" ? "before" : "after";
  if (start == null) return { status: "error", steps: ["The trigger date is missing or not a real date."] };
  if (!Number.isFinite(value) || value < 0 || !Number.isInteger(value)) {
    return { status: "error", steps: ["The period length is missing or not a whole number."] };
  }
  const sign = direction === "before" ? -1 : 1;
  steps.push(`${direction === "before" ? "Counting back from" : "Period runs from"}: ${formatLong(start)}.`);

  let end;
  if (unit === "months") {
    end = addMonths(start, sign * value);
    steps.push(`${value} calendar month${value === 1 ? "" : "s"} ${direction} that date gives ${formatLong(end)}.`);
  } else if (unit === "weeks") {
    end = start + sign * value * 7 * DAY_MS;
    steps.push(`${value} week${value === 1 ? "" : "s"} = ${value * 7} calendar days ${direction} that date gives ${formatLong(end)}.`);
  } else if (dayCount === "calendar") {
    end = start + sign * value * DAY_MS;
    steps.push(`${value} calendar day${value === 1 ? "" : "s"} ${direction} that date, not counting the trigger day itself, gives ${formatLong(end)}.`);
  } else {
    let t = start, counted = 0;
    const skipped = [];
    while (counted < value) {
      t += sign * DAY_MS;
      if (countsAsDay(t, dayCount, hols)) counted += 1;
      else skipped.push(formatLong(t));
    }
    end = t;
    steps.push(`Count ${value} ${DAY_COUNT_WORDS[dayCount]} ${direction} that date, not counting the trigger day itself.`);
    if (skipped.length) steps.push(`Days not counted: ${skipped.join("; ")}.`);
    steps.push(`The ${ordinal(value)} counted day is ${formatLong(end)}.`);
  }
  if (direction === "before") steps.push(`The step must be taken no later than ${formatLong(end)}.`);
  else steps.push(`Deadline: ${formatLong(end)}.`);
  return { status: "date", date: formatISO(end), long: formatLong(end), steps };
}

function ordinal(n) {
  const s = ["th", "st", "nd", "rd"], v = n % 100;
  return n + (s[(v - 20) % 10] || s[v] || s[0]);
}

export function daysFromToday(isoDate, todayISO) {
  const a = parseDate(isoDate), b = parseDate(todayISO);
  if (a == null || b == null) return null;
  return Math.round((a - b) / DAY_MS);
}

export function todayISO() {
  const d = new Date();
  return formatISO(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
}
