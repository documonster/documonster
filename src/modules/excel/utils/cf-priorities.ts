import { ExcelError } from "@excel/errors";

/**
 * The priorities a sheet's conditional-formatting rules are written with — one function for XLSX and XLSB, so a
 * workbook evaluates its rules in the same order whichever container it is saved in.
 *
 * Rules are taken in the order their stated priorities give, ties and unstated ones in the sheet's order and the
 * unstated after every stated one; each is then given its stated number when that number is still ahead of the rule
 * before it and free, and the next free number after that otherwise. So a stated number is kept wherever it can be —
 * Excel keeps the numbers a file states — the order the model describes is never changed, and no two rules share one.
 *
 * Two earlier rules were each wrong a different way. XLSX kept duplicates, leaving the order of tied rules to the
 * reader, and numbered an unstated rule from the highest stated priority itself, so it tied with that rule. XLSB kept
 * the first claim of a number and gave a later duplicate the lowest free one, which could move it ahead of every other
 * rule — `[5, 5, 1]` came out as `5, 1, 2` — and gave an unstated rule the lowest free number too, ahead of the rules
 * that stated theirs, where XLSX put it behind them.
 *
 * @param claimed - Numbers already in use, which this adds to: XLSB's priorities are kept unique across the workbook,
 *   and a streamed workbook numbers its sheets one at a time.
 */
export function resolveCfPriorities(
  rules: readonly object[],
  claimed: Set<number> = new Set()
): Map<object, number> {
  const stated = (rule: object): number | undefined => {
    const priority = (rule as { priority?: unknown }).priority;
    return typeof priority === "number" &&
      Number.isInteger(priority) &&
      priority > 0 &&
      priority <= MAX_CF_PRIORITY
      ? priority
      : undefined;
  };
  const ordered = rules
    .map((rule, index) => ({ rule, index, stated: stated(rule) }))
    .sort(
      (a, b) =>
        (a.stated ?? Number.POSITIVE_INFINITY) - (b.stated ?? Number.POSITIVE_INFINITY) ||
        a.index - b.index
    );
  // Numbered keeping what is stated where it can be; when that runs past the largest priority the formats hold —
  // a rule stated at the top, then one after it — numbered afresh from 1 instead, in the same order.
  const assigned =
    assign(ordered, claimed, true) ?? assign(ordered, claimed, false) ?? tooMany(rules.length);
  for (const priority of assigned.values()) {
    claimed.add(priority);
  }
  return assigned;
}

/** The largest priority either format holds: XLSX's `priority` is an `xsd:int`, XLSB's `iPri` a signed 32-bit one. */
export const MAX_CF_PRIORITY = 0x7fffffff;

/** Each rule's priority in `ordered`'s order — kept from `stated` when `keep` — or `undefined` past the largest. */
function assign(
  ordered: readonly { readonly rule: object; readonly stated: number | undefined }[],
  claimed: ReadonlySet<number>,
  keep: boolean
): Map<object, number> | undefined {
  const priorities = new Map<object, number>();
  let previous = 0;
  for (const { rule, stated: wanted } of ordered) {
    let priority = Math.max(keep ? (wanted ?? 0) : 0, previous + 1);
    while (claimed.has(priority)) {
      priority++;
    }
    if (priority > MAX_CF_PRIORITY) {
      return undefined;
    }
    priorities.set(rule, priority);
    previous = priority;
  }
  return priorities;
}

/** Only a workbook with more rules than priorities — two thousand million — gets here. */
function tooMany(count: number): never {
  throw new ExcelError(
    `Write conditional formatting: ${count} rule(s) need more priorities than remain below ${MAX_CF_PRIORITY + 1}`
  );
}

/** {@link resolveCfPriorities} over one numbering — a workbook's, shared by its sheets. */
export type CfPriorities = (rules: readonly object[]) => ReadonlyMap<object, number>;
