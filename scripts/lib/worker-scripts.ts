/**
 * The worker scripts the package starts, and how to read their text from a built tree.
 *
 * A worker's source reaches a browser as a *string* — handed to `new Blob([…])`, or exported by a module that
 * generates it — so no parse of the files that ship sees inside it, and a syntax the floor cannot parse there fails
 * only once a worker starts. Two checks read these scripts: `verify-browser-syntax.ts` refuses the syntax it knows
 * of, and `verify-browser-floor.ts` hands them to the floor's own engines. Both read them here, so they cannot
 * disagree about which workers there are or what each one runs.
 */
import fs from "node:fs";
import path from "node:path";
import { pathToFileURL } from "node:url";

import { NodeFlags, SyntaxKind } from "typescript/unstable/ast";
import type { Expression, NewExpression, Node, SourceFile } from "typescript/unstable/ast";
import {
  isArrayLiteralExpression,
  isAsExpression,
  isBinaryExpression,
  isBindingElement,
  isFunctionDeclaration,
  isIdentifier,
  isNewExpression,
  isNoSubstitutionTemplateLiteral,
  isObjectLiteralExpression,
  isParameterDeclaration,
  isParenthesizedExpression,
  isPropertyAccessExpression,
  isPropertyAssignment,
  isSatisfiesExpression,
  isStringLiteral,
  isTaggedTemplateExpression,
  isTemplateExpression,
  isVariableDeclaration,
  isVariableDeclarationList
} from "typescript/unstable/ast/is";

import { parseSources } from "./typescript.ts";
import type { Parser } from "./typescript.ts";

/**
 * Every built file that starts a worker, relative to the built tree (`dist`), and where the worker's source is:
 * `"inline"` when the file spells it out in a `new Blob([…])`, or the built module that exports it — a string, or a
 * function returning one.
 */
export const WORKER_SPAWNERS: readonly {
  readonly name: string;
  readonly file: string;
  readonly script: "inline" | { readonly module: string; readonly export: string };
}[] = [
  {
    name: "inflate worker",
    file: "esm/modules/archive/unzip/stream.browser.js",
    script: "inline"
  },
  {
    name: "csv worker",
    file: "esm/modules/csv/worker/pool.browser.js",
    script: {
      module: "esm/modules/csv/worker/worker-script.generated.js",
      export: "CSV_WORKER_SCRIPT"
    }
  },
  {
    name: "compression worker",
    file: "esm/modules/archive/compression/worker-pool/pool.browser.js",
    script: {
      module: "esm/modules/archive/compression/worker-pool/worker-script.js",
      export: "generateWorkerScript"
    }
  }
];

/** Every `const` declared exactly once in `file`, by name, to its initializer. */
export function singleConsts(file: SourceFile): Map<string, Expression | undefined> {
  const consts = new Map<string, Expression | undefined>();
  const visit = (node: Node): void => {
    if (isVariableDeclaration(node) && isIdentifier(node.name)) {
      const list = node.parent;
      const isConst =
        isVariableDeclarationList(list) && (list.flags & NodeFlags.BlockScoped) === NodeFlags.Const;
      const name = node.name.text;
      consts.set(name, consts.has(name) || !isConst ? undefined : node.initializer);
    } else if (
      (isParameterDeclaration(node) || isBindingElement(node) || isFunctionDeclaration(node)) &&
      node.name &&
      isIdentifier(node.name)
    ) {
      consts.set(node.name.text, undefined);
    }
    node.forEachChild(visit);
  };
  visit(file);
  return consts;
}

/** The text of `node` as far as `consts` lets it be known, with every computed part as `fill`. */
export function staticText(
  node: Expression,
  fill: string,
  consts: Map<string, Expression | undefined>,
  seen = new Set<string>()
): string | undefined {
  const at = (child: Expression): string | undefined => staticText(child, fill, consts, seen);
  if (isStringLiteral(node) || isNoSubstitutionTemplateLiteral(node)) {
    return node.text;
  }
  if (isParenthesizedExpression(node) || isAsExpression(node) || isSatisfiesExpression(node)) {
    return at(node.expression);
  }
  if (isTemplateExpression(node)) {
    return (
      node.head.text +
      node.templateSpans.map(span => (at(span.expression) ?? fill) + span.literal.text).join("")
    );
  }
  if (
    isTaggedTemplateExpression(node) &&
    isPropertyAccessExpression(node.tag) &&
    isIdentifier(node.tag.expression) &&
    node.tag.expression.text === "String" &&
    node.tag.name.text === "raw"
  ) {
    const template = node.template;
    return isNoSubstitutionTemplateLiteral(template)
      ? (template.rawText ?? template.text)
      : (template.head.rawText ?? template.head.text) +
          template.templateSpans
            .map(
              span => (at(span.expression) ?? fill) + (span.literal.rawText ?? span.literal.text)
            )
            .join("");
  }
  if (isBinaryExpression(node) && node.operatorToken.kind === SyntaxKind.PlusToken) {
    const left = at(node.left);
    const right = at(node.right);
    return left === undefined && right === undefined ? undefined : (left ?? fill) + (right ?? fill);
  }
  if (isIdentifier(node) && !seen.has(node.text)) {
    const initializer = consts.get(node.text);
    return initializer
      ? staticText(initializer, fill, consts, new Set(seen).add(node.text))
      : undefined;
  }
  return undefined;
}

/** The `type` a `new Blob(parts, { type })` call gives, if the file spells it out. */
function blobType(
  node: NewExpression,
  consts: Map<string, Expression | undefined>
): string | undefined {
  const options = node.arguments?.[1];
  if (!options || !isObjectLiteralExpression(options)) {
    return undefined;
  }
  for (const property of options.properties) {
    if (
      isPropertyAssignment(property) &&
      isIdentifier(property.name) &&
      property.name.text === "type"
    ) {
      return staticText(property.initializer, "", consts);
    }
  }
  return undefined;
}

/**
 * The script `node` puts in a Blob, when it is a `new Blob([…], { type: "…javascript" })` whose text the file spells
 * out. `undefined` for any other node, and for a script assembled at run time, which cannot be read here.
 */
export function blobScript(
  node: Node,
  consts: Map<string, Expression | undefined>
): string | undefined {
  if (
    !isNewExpression(node) ||
    !isIdentifier(node.expression) ||
    node.expression.text !== "Blob" ||
    !/javascript/i.test(blobType(node, consts) ?? "")
  ) {
    return undefined;
  }
  const parts = node.arguments?.[0];
  if (!parts || !isArrayLiteralExpression(parts) || parts.elements.length === 0) {
    return undefined;
  }
  const text = parts.elements.map(part => staticText(part, "", consts));
  return text.every(part => part !== undefined) ? text.join("") : undefined;
}

/** Every Blob script the JavaScript `source` spells out, in order. */
async function blobScripts(source: string, parser: Parser | undefined): Promise<string[]> {
  const input = { text: source, kind: "js" } as const;
  const file = (await (parser ? parser.parse([input]) : parseSources([input])))[0]!;
  const consts = singleConsts(file);
  const found: string[] = [];
  const visit = (node: Node): void => {
    const script = blobScript(node, consts);
    if (script !== undefined) {
      found.push(script);
    }
    node.forEachChild(visit);
  };
  visit(file);
  return found;
}

/** A worker's script, as read from a built tree. `inline` when its spawner spells it out in a Blob. */
export interface WorkerScript {
  readonly name: string;
  /** The built file the text was read from, relative to the tree: the spawner, or the module that exports it. */
  readonly source: string;
  readonly inline: boolean;
  readonly text: string;
}

/**
 * The text of every worker in {@link WORKER_SPAWNERS}, read from the built tree at `dist`, and what stopped any of
 * them being read — a file that is gone, an inline script no longer spelled out, an export that is not a script.
 * A worker that cannot be read is reported rather than left out, so neither check can pass without it. `parser`
 * parses an inline script's spawner, when the caller already has a compiler process running.
 */
export async function readWorkerScripts(
  dist: string,
  parser?: Parser
): Promise<{ scripts: WorkerScript[]; problems: string[] }> {
  const scripts: WorkerScript[] = [];
  const problems: string[] = [];
  for (const { name, file, script } of WORKER_SPAWNERS) {
    const spawner = path.join(dist, file);
    if (!fs.existsSync(spawner)) {
      problems.push(`${file}: listed in WORKER_SPAWNERS, but does not exist`);
      continue;
    }
    if (script === "inline") {
      const found = await blobScripts(fs.readFileSync(spawner, "utf8"), parser);
      if (found.length !== 1) {
        problems.push(
          `${file}: WORKER_SPAWNERS says it spells out its worker script in a Blob, but ${found.length} were read`
        );
        continue;
      }
      scripts.push({ name, source: file, inline: true, text: found[0]! });
      continue;
    }
    const module = path.join(dist, script.module);
    if (!fs.existsSync(module)) {
      problems.push(`${script.module}: listed as holding a worker script, but does not exist`);
      continue;
    }
    const exported = ((await import(pathToFileURL(module).href)) as Record<string, unknown>)[
      script.export
    ];
    const text = typeof exported === "function" ? (exported as () => unknown)() : exported;
    if (typeof text !== "string" || text.length === 0) {
      problems.push(`${script.module}: ${script.export} did not yield a worker script`);
      continue;
    }
    scripts.push({ name, source: script.module, inline: false, text });
  }
  return { scripts, problems };
}
