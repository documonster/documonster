/**
 * Building a writer's loss report — the features a model carries that a binary writer (`.xlsb`, `.xls`) does not emit.
 * Shared so every writer words a counted feature and a kept-as-read setting the same way.
 */

import { findKeptSheetSettings } from "@excel/utils/sheet-settings-checks";

/** Report `name` when `count` is positive: alone for one, with its count for more. */
export function addCountedLoss(losses: string[], name: string, count: number): void {
  if (count > 0) {
    losses.push(count === 1 ? name : `${name} (${count})`);
  }
}

/**
 * Report every sheet setting a reader kept as read because it is outside the format's vocabulary: a binary format
 * stores these as codes and numbers, so there is no record to put the text in.
 */
export function addKeptSheetSettingLosses(losses: string[], worksheet: object): void {
  for (const { path, value } of findKeptSheetSettings(worksheet)) {
    losses.push(`${path} ${JSON.stringify(value)}, kept as read from a file`);
  }
}
