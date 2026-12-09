/**
 * DOCX Reader - Misc Metadata Parsers
 *
 * Parses small document metadata XML files that don't justify their own files:
 * - webSettings.xml (WebSettings)
 * - people.xml (PersonInfo[])
 *
 * Theme and settings parsing live in `theme-parser.ts` and `settings-parser.ts`.
 * Re-exports them for backward compatibility.
 */

import type { Mutable } from "@word/core/internal-utils";
import { attrInt, attrVal, boolToggle, findChildNs } from "@word/reader/parse-utils";
import { parsePartXml } from "@word/reader/part-xml";
import type { PersonInfo, WebSettings } from "@word/types";

// Backward-compatible re-exports.
export { parseThemeXml } from "@word/reader/theme-parser";
export { parseSettingsXml } from "@word/reader/settings-parser";

/** Parse word/webSettings.xml. */
export function parseWebSettings(xmlStr: string, maxDepth?: number): WebSettings {
  const doc = parsePartXml(xmlStr, maxDepth);
  const root = doc.root;
  const ws: Mutable<WebSettings> & Record<string, unknown> = {};

  const ofbEl = findChildNs(root, "optimizeForBrowser");
  if (ofbEl) {
    const ofb: { target?: string; majorVersion?: number } = {};
    const target = attrVal(ofbEl, "target");
    if (target) {
      ofb.target = target;
    }
    const mv = attrInt(ofbEl, "majorVersion");
    if (mv !== undefined) {
      ofb.majorVersion = mv;
    }
    ws.optimizeForBrowser = ofb;
  }
  // Not inherited, so off is what absent is: `w:val="0"` reads as no flag.
  if (boolToggle(root, "allowPNG") === true) {
    ws.allowPng = true;
  }
  // Not inherited, so off is what absent is: `w:val="0"` reads as no flag.
  if (boolToggle(root, "relyOnVML") === true) {
    ws.relyOnVml = true;
  }
  // Not inherited, so off is what absent is: `w:val="0"` reads as no flag.
  if (boolToggle(root, "doNotSaveAsSingleFile") === true) {
    ws.doNotSaveAsSingleFile = true;
  }
  // Not inherited, so off is what absent is: `w:val="0"` reads as no flag.
  if (boolToggle(root, "doNotOrganizeInFolder") === true) {
    ws.doNotOrganizeInFolder = true;
  }
  // Not inherited, so off is what absent is: `w:val="0"` reads as no flag.
  if (boolToggle(root, "useTargetMachineType") === true) {
    ws.useTargetMachineType = true;
  }
  return ws;
}

/** Parse word/people.xml. */
export function parsePeople(xmlStr: string, maxDepth?: number): PersonInfo[] {
  const doc = parsePartXml(xmlStr, maxDepth);
  const root = doc.root;
  const people: PersonInfo[] = [];
  for (const personEl of root.children) {
    if (personEl.type !== "element") {
      continue;
    }
    const author = personEl.attributes["w15:author"] ?? personEl.attributes["author"];
    if (!author) {
      continue;
    }
    const info: Mutable<PersonInfo> = { author };
    // presenceInfo
    for (const child of personEl.children) {
      if (child.type === "element" && child.name.endsWith("presenceInfo")) {
        const pi: { providerId?: string; userId?: string } = {};
        const providerId = child.attributes["w15:providerId"] ?? child.attributes["providerId"];
        if (providerId) {
          pi.providerId = providerId;
        }
        const userId = child.attributes["w15:userId"] ?? child.attributes["userId"];
        if (userId) {
          pi.userId = userId;
        }
        if (Object.keys(pi).length > 0) {
          info.presenceInfo = pi;
        }
        break;
      }
    }
    people.push(info);
  }
  return people;
}
