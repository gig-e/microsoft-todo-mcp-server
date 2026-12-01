// src/recurrence.ts
//
// Recurring tasks for create-task and update-task. Ported from upstream
// (jordanburke/microsoft-todo-mcp-server, PRs #32 and #33), including the rules it
// established against live Graph. Kept apart from todo-index.ts so it can be tested.
//
// See https://learn.microsoft.com/en-us/graph/api/resources/recurrencepattern and
// https://learn.microsoft.com/en-us/graph/api/resources/recurrencerange
import { z } from "zod"

const DAYS = ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"] as const

const recurrencePatternSchema = z.object({
  type: z
    .enum(["daily", "weekly", "absoluteMonthly", "relativeMonthly", "absoluteYearly", "relativeYearly"])
    .describe(
      "Recurrence pattern type. daily | weekly | absoluteMonthly (e.g. 15th of every N months) | relativeMonthly (e.g. 2nd Tuesday of every N months) | absoluteYearly | relativeYearly.",
    ),
  interval: z
    .number()
    .int()
    .min(1)
    .max(255)
    .describe("How often the pattern repeats (1 = every period, 2 = every second, ...)."),
  month: z.number().int().min(1).max(12).optional().describe("Month for absoluteYearly / relativeYearly (1-12)."),
  dayOfMonth: z.number().int().min(1).max(31).optional().describe("Day of month for absoluteMonthly / absoluteYearly."),
  daysOfWeek: z.array(z.enum(DAYS)).optional().describe("Days of week for weekly / relativeMonthly / relativeYearly."),
  firstDayOfWeek: z.enum(DAYS).optional().describe("Which day is the start of the week (defaults to sunday)."),
  index: z
    .enum(["first", "second", "third", "fourth", "last"])
    .optional()
    .describe("Ordinal position for relativeMonthly / relativeYearly (e.g. 'second' Tuesday)."),
})

const recurrenceRangeSchema = z.object({
  type: z
    .enum(["endDate", "noEnd", "numbered"])
    .describe(
      "How long the recurrence repeats: endDate (stops at endDate), noEnd (forever), numbered (stops after N occurrences).",
    ),
  startDate: z
    .string()
    .optional()
    .describe("ISO date YYYY-MM-DD the recurrence starts. Defaults to the task's due date."),
  endDate: z.string().optional().describe("Required when type=endDate; ISO date YYYY-MM-DD."),
  numberOfOccurrences: z
    .number()
    .int()
    .min(1)
    .optional()
    .describe("Required when type=numbered; how many occurrences before stopping."),
  recurrenceTimeZone: z
    .string()
    .optional()
    .describe(
      "IANA timezone for the recurrence. Upstream saw Microsoft To Do store 'Asia/Kolkata' as UTC in a live test, keeping only the due date's day, not its time.",
    ),
})

export const recurrenceSchema = z
  .object({
    pattern: recurrencePatternSchema,
    range: recurrenceRangeSchema,
  })
  .describe(
    "Recurrence rule. Omit to leave the task one-off. To stop an existing recurring task, set recurrence to null via update-task.",
  )

export type RecurrenceInput = z.infer<typeof recurrenceSchema>

/** A recurrence as Graph returns it. Graph fills every field on read, whatever the type. */
export interface StoredRecurrence {
  pattern: {
    type: string
    interval: number
    month?: number
    dayOfMonth?: number
    daysOfWeek?: string[]
    firstDayOfWeek?: string
    index?: string
  }
  range: {
    type: string
    startDate?: string
    endDate?: string
    numberOfOccurrences?: number
    recurrenceTimeZone?: string
  }
}

// Which optional fields each pattern and range type requires and accepts. Graph answers a
// missing required field with a 400 that names no field, so the server checks before
// sending. Upstream found that live Graph silently drops a field the type does not use
// (dayOfMonth on weekly, firstDayOfWeek on relativeMonthly) instead of the documented
// error, so those are refused too: the caller would otherwise believe the field took effect.
const PATTERN_FIELDS: Record<string, { required: string[]; allowed: string[] }> = {
  daily: { required: [], allowed: [] },
  weekly: { required: ["daysOfWeek"], allowed: ["daysOfWeek", "firstDayOfWeek"] },
  absoluteMonthly: { required: ["dayOfMonth"], allowed: ["dayOfMonth"] },
  relativeMonthly: { required: ["daysOfWeek"], allowed: ["daysOfWeek", "index"] },
  absoluteYearly: { required: ["dayOfMonth", "month"], allowed: ["dayOfMonth", "month"] },
  relativeYearly: { required: ["daysOfWeek", "month"], allowed: ["daysOfWeek", "month", "index"] },
}
const RANGE_FIELDS: Record<string, { required: string[]; allowed: string[] }> = {
  noEnd: { required: [], allowed: [] },
  endDate: { required: ["endDate"], allowed: ["endDate"] },
  numbered: { required: ["numberOfOccurrences"], allowed: ["numberOfOccurrences"] },
}
const PATTERN_OPTIONAL = ["month", "dayOfMonth", "daysOfWeek", "firstDayOfWeek", "index"] as const
const RANGE_OPTIONAL = ["endDate", "numberOfOccurrences"] as const

function fieldProblem(
  kind: string,
  type: string,
  value: Record<string, unknown>,
  fields: { required: string[]; allowed: string[] },
  optional: readonly string[],
): string | null {
  const missing = fields.required.filter((field) => {
    const given = value[field]
    return given === undefined || (Array.isArray(given) && given.length === 0)
  })
  if (missing.length) return `A ${type} ${kind} needs ${missing.join(" and ")}.`
  const extra = optional.filter((field) => value[field] !== undefined && !fields.allowed.includes(field))
  if (extra.length) return `A ${type} ${kind} does not use ${extra.join(" or ")}; leave it out.`
  return null
}

/** The first rule the recurrence breaks, as a message for the caller, or null if none. */
export function recurrenceProblem({ pattern, range }: RecurrenceInput): string | null {
  return (
    fieldProblem("pattern", pattern.type, pattern, PATTERN_FIELDS[pattern.type], PATTERN_OPTIONAL) ??
    fieldProblem("range", range.type, range, RANGE_FIELDS[range.type], RANGE_OPTIONAL)
  )
}

/**
 * The Graph body for a checked recurrence. range.startDate defaults to the due date's
 * calendar day. A weekly pattern gets firstDayOfWeek, which the docs list as required for
 * weekly; Graph defaulted it to sunday in upstream's live testing, so this matches either way.
 */
export function toGraphRecurrence({ pattern, range }: RecurrenceInput, dueISO: string): RecurrenceInput {
  return {
    pattern: pattern.type === "weekly" ? { firstDayOfWeek: "sunday", ...pattern } : { ...pattern },
    range: { ...range, startDate: range.startDate ?? dueISO.substring(0, 10) },
  }
}

/**
 * A stored recurrence as one readable line, e.g.
 * "every 2 weekly on friday (range: numbered, 5x, ends 2027-01-15)". Graph fills every
 * field on read (index "first", endDate "0001-01-01", zeros), so only the fields the
 * pattern type uses are shown.
 */
export function formatRecurrence({ pattern, range }: StoredRecurrence): string {
  const every = pattern.interval > 1 ? `every ${pattern.interval}` : "every"
  let text = `${every} ${pattern.type
    .replace(/([A-Z])/g, " $1")
    .trim()
    .toLowerCase()}`
  const relative = pattern.type === "relativeMonthly" || pattern.type === "relativeYearly"
  if ((pattern.type === "weekly" || relative) && pattern.daysOfWeek?.length) {
    text += ` on ${relative && pattern.index ? `the ${pattern.index} ` : ""}${pattern.daysOfWeek.join("/")}`
  }
  if ((pattern.type === "absoluteMonthly" || pattern.type === "absoluteYearly") && pattern.dayOfMonth) {
    text += ` on day ${pattern.dayOfMonth}`
  }
  if ((pattern.type === "absoluteYearly" || pattern.type === "relativeYearly") && pattern.month) {
    text += ` of month ${pattern.month}`
  }
  let rangeText = range.type
  if (range.type === "endDate" && range.endDate) rangeText += ` until ${range.endDate}`
  if (range.type === "numbered" && range.numberOfOccurrences) {
    rangeText += `, ${range.numberOfOccurrences}x`
    // Graph computes the last occurrence's date for a numbered range; show it when present.
    if (range.endDate && range.endDate !== "0001-01-01") rangeText += `, ends ${range.endDate}`
  }
  return `${text} (range: ${rangeText})`
}
