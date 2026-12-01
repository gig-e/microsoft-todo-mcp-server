import { describe, expect, it } from "vitest"

import {
  formatRecurrence,
  type RecurrenceInput,
  recurrenceProblem,
  recurrenceSchema,
  type StoredRecurrence,
  toGraphRecurrence,
} from "./recurrence.js"

const rule = (pattern: Record<string, unknown>, range: Record<string, unknown>): RecurrenceInput =>
  recurrenceSchema.parse({ pattern, range })

describe("recurrenceProblem", () => {
  it.each([
    [
      "absoluteMonthly without dayOfMonth",
      { type: "absoluteMonthly", interval: 1 },
      { type: "noEnd" },
      "needs dayOfMonth",
    ],
    [
      "absoluteYearly without month",
      { type: "absoluteYearly", interval: 1, dayOfMonth: 4 },
      { type: "noEnd" },
      "needs month",
    ],
    [
      "weekly without daysOfWeek",
      { type: "weekly", interval: 1, daysOfWeek: [] },
      { type: "noEnd" },
      "needs daysOfWeek",
    ],
    [
      "weekly with dayOfMonth",
      { type: "weekly", interval: 1, daysOfWeek: ["monday"], dayOfMonth: 3 },
      { type: "noEnd" },
      "does not use dayOfMonth",
    ],
    [
      "relativeMonthly with firstDayOfWeek",
      { type: "relativeMonthly", interval: 1, daysOfWeek: ["tuesday"], firstDayOfWeek: "monday" },
      { type: "noEnd" },
      "does not use firstDayOfWeek",
    ],
    ["endDate range without endDate", { type: "daily", interval: 1 }, { type: "endDate" }, "needs endDate"],
    [
      "numbered range without a count",
      { type: "daily", interval: 1 },
      { type: "numbered" },
      "needs numberOfOccurrences",
    ],
    [
      "noEnd range with an endDate",
      { type: "daily", interval: 1 },
      { type: "noEnd", endDate: "2027-01-01" },
      "does not use endDate",
    ],
  ])("refuses %s", (_name, pattern, range, message) => {
    expect(recurrenceProblem(rule(pattern, range))).toContain(message)
  })

  it.each([
    [{ type: "daily", interval: 1 }, { type: "noEnd" }],
    [
      { type: "absoluteMonthly", interval: 1, dayOfMonth: 15 },
      { type: "numbered", numberOfOccurrences: 12 },
    ],
    [{ type: "weekly", interval: 2, daysOfWeek: ["friday"], firstDayOfWeek: "monday" }, { type: "noEnd" }],
    [{ type: "relativeYearly", interval: 1, daysOfWeek: ["thursday"], month: 11, index: "fourth" }, { type: "noEnd" }],
    [
      { type: "absoluteYearly", interval: 1, dayOfMonth: 4, month: 9 },
      { type: "endDate", endDate: "2030-09-04" },
    ],
  ])("accepts %j", (pattern, range) => {
    expect(recurrenceProblem(rule(pattern, range))).toBeNull()
  })

  it("the schema itself refuses an interval of 0 and an unknown pattern type", () => {
    expect(
      recurrenceSchema.safeParse({ pattern: { type: "daily", interval: 0 }, range: { type: "noEnd" } }).success,
    ).toBe(false)
    expect(
      recurrenceSchema.safeParse({ pattern: { type: "hourly", interval: 1 }, range: { type: "noEnd" } }).success,
    ).toBe(false)
  })
})

describe("toGraphRecurrence", () => {
  it("defaults range.startDate to the due date's calendar day", () => {
    const body = toGraphRecurrence(
      rule({ type: "absoluteMonthly", interval: 1, dayOfMonth: 15 }, { type: "noEnd" }),
      "2026-12-15T09:00:00Z",
    )
    expect(body.range.startDate).toBe("2026-12-15")
  })

  it("keeps a startDate the caller gave", () => {
    const body = toGraphRecurrence(
      rule({ type: "daily", interval: 1 }, { type: "noEnd", startDate: "2027-01-01" }),
      "2026-12-15T09:00:00Z",
    )
    expect(body.range.startDate).toBe("2027-01-01")
  })

  it("gives a weekly rule firstDayOfWeek, which the docs list as required, unless the caller set one", () => {
    const weekly = (extra: Record<string, unknown>) =>
      toGraphRecurrence(
        rule({ type: "weekly", interval: 1, daysOfWeek: ["monday"], ...extra }, { type: "noEnd" }),
        "2026-12-15",
      )
    expect(weekly({}).pattern.firstDayOfWeek).toBe("sunday")
    expect(weekly({ firstDayOfWeek: "monday" }).pattern.firstDayOfWeek).toBe("monday")
  })

  it("adds nothing to a non-weekly pattern", () => {
    const body = toGraphRecurrence(rule({ type: "daily", interval: 3 }, { type: "noEnd" }), "2026-12-15")
    expect(body.pattern).toEqual({ type: "daily", interval: 3 })
  })
})

describe("formatRecurrence", () => {
  // Graph fills every field on read, whatever the type; upstream took these shapes from a live account.
  const stored = (pattern: Record<string, unknown>, range: Record<string, unknown>): StoredRecurrence =>
    ({
      pattern: { month: 0, dayOfMonth: 0, daysOfWeek: [], firstDayOfWeek: "sunday", index: "first", ...pattern },
      range: {
        startDate: "2026-11-20",
        endDate: "0001-01-01",
        recurrenceTimeZone: "UTC",
        numberOfOccurrences: 0,
        ...range,
      },
    }) as StoredRecurrence

  it.each([
    [
      { type: "weekly", interval: 2, daysOfWeek: ["friday"] },
      { type: "numbered", endDate: "2027-01-15", numberOfOccurrences: 5 },
      "every 2 weekly on friday (range: numbered, 5x, ends 2027-01-15)",
    ],
    [
      { type: "relativeMonthly", interval: 1, daysOfWeek: ["tuesday"], index: "second" },
      { type: "noEnd" },
      "every relative monthly on the second tuesday (range: noEnd)",
    ],
    [
      { type: "absoluteYearly", interval: 1, dayOfMonth: 4, month: 9 },
      { type: "endDate", endDate: "2030-09-04" },
      "every absolute yearly on day 4 of month 9 (range: endDate until 2030-09-04)",
    ],
    [
      { type: "absoluteMonthly", interval: 1, dayOfMonth: 15 },
      { type: "numbered", numberOfOccurrences: 3 },
      "every absolute monthly on day 15 (range: numbered, 3x)",
    ],
    [{ type: "daily", interval: 1 }, { type: "noEnd" }, "every daily (range: noEnd)"],
  ])("renders %j", (pattern, range, expected) => {
    expect(formatRecurrence(stored(pattern, range))).toBe(expected)
  })
})
