import { test } from "node:test";
import assert from "node:assert/strict";
import { calculateDeadline, daysFromToday } from "../src/js/deadlines.js";

const d = (triggerDate, period) => calculateDeadline({ triggerDate, period });

test("NEC4 cl. 61.3: 8 weeks from 8 Oct 2026 is 3 Dec 2026", () => {
  const r = d("2026-10-08", { type: "fixed", value: 8, unit: "weeks" });
  assert.equal(r.date, "2026-12-03");
});

test("NEC4 cl. 61.4: 1 week from 17 Nov 2026 is 24 Nov 2026", () => {
  assert.equal(d("2026-11-17", { type: "fixed", value: 1, unit: "weeks" }).date, "2026-11-24");
});

test("FIDIC 20.2.1: 28 calendar days from 1 Dec 2026 is 29 Dec 2026", () => {
  assert.equal(d("2026-12-01", { type: "fixed", value: 28, unit: "days", dayCount: "calendar" }).date, "2026-12-29");
});

test("Construction Act style: 5 days excluding bank holidays across Christmas 2026", () => {
  // From 22 Dec: 23, 24, (25 excluded), 26, 27, (28 substitute Boxing Day excluded), 29 -> 5th counted day is 29 Dec
  const r = d("2026-12-22", { type: "fixed", value: 5, unit: "days", dayCount: "excluding_bank_holidays" });
  assert.equal(r.date, "2026-12-29");
  assert.ok(r.steps.some((s) => s.includes("Friday 25 December 2026")));
});

test("Pay less notice: not later than 5 days before final date of 15 Jan 2027", () => {
  // Counting back excluding bank holidays: 14, 13, 12, 11, 10 -> 10 Jan 2027
  const r = d("2027-01-15", { type: "fixed", value: 5, unit: "days", dayCount: "excluding_bank_holidays", direction: "before" });
  assert.equal(r.date, "2027-01-10");
});

test("Working days skip weekends and Easter 2027", () => {
  // From Thu 25 Mar 2027: Fri 26 (Good Friday, skip), Sat, Sun, Mon 29 (Easter Monday, skip), Tue 30 = 1, Wed 31 = 2
  assert.equal(d("2027-03-25", { type: "fixed", value: 2, unit: "days", dayCount: "working" }).date, "2027-03-31");
});

test("Months clamp to end of month", () => {
  assert.equal(d("2027-01-31", { type: "fixed", value: 1, unit: "months" }).date, "2027-02-28");
});

test("JCT fixing Completion Date: 12 weeks", () => {
  assert.equal(d("2026-11-26", { type: "fixed", value: 12, unit: "weeks" }).date, "2027-02-18");
});

test("ASAP and none", () => {
  assert.equal(d("2026-11-30", { type: "asap" }).status, "asap");
  assert.equal(d("2026-11-30", { type: "none" }).status, "none");
});

test("Bad input is reported, not guessed", () => {
  assert.equal(d("2026-02-30", { type: "fixed", value: 5, unit: "days" }).status, "error");
  assert.equal(d("2026-02-01", { type: "fixed", value: "x", unit: "days" }).status, "error");
});

test("Days from today", () => {
  assert.equal(daysFromToday("2026-12-03", "2026-12-01"), 2);
  assert.equal(daysFromToday("2026-11-27", "2026-12-01"), -4);
});
