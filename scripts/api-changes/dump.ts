/**
 * Read the public API of a package — every name every `exports` subpath publishes — into a flat record, so two
 * releases can be compared name by name. Used by `scripts/api-changes.ts`.
 *
 * Each record key is `<entry> :: <name>`, where `<name>` is the path to the member: `Cell.setValue` for a namespace
 * member, `Pdf.Editor#toBuffer` for an instance member, `Pdf.Editor.read` for a static, `WorkbookReadOptions.password?`
 * for a field. Namespaces are walked recursively; a function keeps every overload; a class keeps its constructor,
 * its public instance members and its public statics; an interface or an object type alias keeps every field.
 *
 * The declarations are read with the TypeScript checker, through TypeScript 7's JavaScript API. That API is a pipe
 * to the compiler process, so every checker question is a round trip: the answers are cached by the identity of what
 * was asked about (`Checker` below), questions about many nodes at once are asked at once, and {@link dumpApis}
 * reads both spellings of the record — published and declared names — from one load of the program, the second from
 * the cache.
 */
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

import { ModifierFlags, SyntaxKind, getJSDocTags } from "typescript/unstable/ast";
import type {
  ClassDeclaration,
  Declaration,
  EnumMember,
  ExpressionWithTypeArguments,
  Identifier,
  InterfaceDeclaration,
  JSDocComment,
  JSDocTag,
  Node,
  NodeArray,
  ParameterDeclaration,
  SourceFile,
  TypeAliasDeclaration,
  TypeParameterDeclaration
} from "typescript/unstable/ast";
import {
  isBindingElement,
  isClassDeclaration,
  isClassExpression,
  isComputedPropertyName,
  isEnumDeclaration,
  isExportDeclaration,
  isExportSpecifier,
  isExpressionWithTypeArguments,
  isGetAccessorDeclaration,
  isImportSpecifier,
  isInterfaceDeclaration,
  isNamespaceImport,
  isPropertyAccessExpression,
  isQualifiedName,
  isSetAccessorDeclaration,
  isTypeAliasDeclaration,
  isTypeReferenceNode
} from "typescript/unstable/ast/is";
import { NodeBuilderFlags, SignatureKind, SymbolFlags, TypeFlags } from "typescript/unstable/sync";
import type {
  IndexInfo,
  NodeHandle,
  Project,
  Signature,
  Symbol as TsSymbol,
  Type,
  TypeParameter
} from "typescript/unstable/sync";

import { withProject } from "../lib/typescript.ts";

export interface ApiEntry {
  kind: string;
  /** The printed signature: one line per overload for a callable. */
  sig: string;
  /**
   * For a callable: its overloads without parameter names, which are not part of a signature's type — `(opts: X)` and
   * `(options: X)` accept the same calls.
   */
  shape?: string;
  /** For a type alias: the type it resolves to, printed with its union members sorted. */
  resolved?: string;
  /** For a type alias: its type parameters. */
  tparams?: string;
  /** The `@deprecated` text when the whole name is deprecated. */
  deprecated: string | false;
  /** The `@deprecated` text when only some of its overloads are. */
  partial?: string;
}

export type ApiRecord = Record<string, ApiEntry>;

export type ApiNames = "published" | "declared";

/** `TypeFormatFlags`, which `typeToString` takes and the API does not export: `NoTruncation`, `InTypeAlias`. */
const TYPE_FORMAT_NO_TRUNCATION = 1;
const TYPE_FORMAT_USE_ALIAS_DEFINED_OUTSIDE_CURRENT_SCOPE = 16384;
const TYPE_FORMAT_IN_TYPE_ALIAS = 8388608;

const FORMAT = TYPE_FORMAT_NO_TRUNCATION | TYPE_FORMAT_USE_ALIAS_DEFINED_OUTSIDE_CURRENT_SCOPE;

/** What `signatureToString(s, undefined, FORMAT)` builds a signature with, before printing it. */
const SIGNATURE_FORMAT =
  NodeBuilderFlags.NoTruncation |
  NodeBuilderFlags.UseAliasDefinedOutsideCurrentScope |
  NodeBuilderFlags.IgnoreErrors |
  NodeBuilderFlags.WriteTypeParametersInQualifiedName;

function norm(s: string): string {
  return s
    .replace(/import\("[^"]*"\)\./g, "")
    .replace(/\s+/g, " ")
    .trim();
}

interface EntryFile {
  sub: string;
  cond: "node" | "browser";
  file: string;
}

function entryFiles(root: string): EntryFile[] {
  const pkg = JSON.parse(fs.readFileSync(path.join(root, "package.json"), "utf8"));
  const out: EntryFile[] = [];
  for (const [sub, spec] of Object.entries<any>(pkg.exports)) {
    if (sub === "./package.json" || typeof spec === "string") {
      continue;
    }
    const node = spec.default?.types ?? spec.types ?? spec.import?.types;
    if (!node) {
      continue;
    }
    const browser = spec.browser?.types ?? node;
    out.push({ sub, cond: "node", file: path.join(root, node) });
    if (browser !== node) {
      out.push({ sub, cond: "browser", file: path.join(root, browser) });
    }
  }
  return out;
}

/** A position-independent name for a node, to key the cache by. */
function nodeKey(node: Node | undefined): string {
  return node ? `${node.getSourceFile().fileName}:${node.pos}:${node.end}:${node.kind}` : "";
}

/**
 * The checker questions this reads declarations with, each answered once: the API's objects are canonical within a
 * project (one `Type` per type id, one `Symbol` per symbol id), so an answer can be keyed by them.
 */
class Checker {
  private readonly answers = new Map<string, unknown>();
  private readonly project: Project;
  constructor(project: Project) {
    this.project = project;
  }

  private once<T>(key: string, ask: () => T): T {
    if (this.answers.has(key)) {
      return this.answers.get(key) as T;
    }
    const answer = ask();
    this.answers.set(key, answer);
    return answer;
  }

  private get checker() {
    return this.project.checker;
  }

  resolve(handle: NodeHandle | undefined): Node | undefined {
    return handle?.resolve(this.project);
  }
  sourceFile(fileName: string): SourceFile | undefined {
    return this.project.program.getSourceFile(fileName);
  }
  sourceFileNames(): readonly string[] {
    return this.project.program.getSourceFileNames();
  }
  /** The symbol at each of `nodes`, asked in one request. */
  symbolsAt(nodes: readonly Node[]): (TsSymbol | undefined)[] {
    const missing = nodes.filter(n => !this.answers.has(`symbolAt|${nodeKey(n)}`));
    if (missing.length > 0) {
      this.checker
        .getSymbolAtLocation(missing)
        .forEach((sym, i) => this.answers.set(`symbolAt|${nodeKey(missing[i])}`, sym));
    }
    return nodes.map(n => this.answers.get(`symbolAt|${nodeKey(n)}`) as TsSymbol | undefined);
  }
  symbolAt(node: Node): TsSymbol | undefined {
    return this.symbolsAt([node])[0];
  }
  aliased(sym: TsSymbol): TsSymbol {
    return this.once(`aliased|${sym.id}`, () => this.checker.getAliasedSymbol(sym));
  }
  exportsOf(sym: TsSymbol): readonly TsSymbol[] {
    return this.once(`exports|${sym.id}`, () =>
      this.ordered(sym, this.checker.getExportsOfModule(sym))
    );
  }
  /**
   * A module's or namespace's exports in the order it declares them, as TypeScript 5's binder entered them: its
   * function declarations first (they are hoisted), then its other declarations, each in source order, then the
   * exports of each `export *` in turn. TypeScript 7 answers in plain source order with the `export *` ones first.
   * The order is the order records are written in, and a consumer that takes the first match (a guide's name index)
   * depends on it.
   */
  private ordered(sym: TsSymbol, exports: readonly TsSymbol[]): readonly TsSymbol[] {
    const containers = sym.declarations
      .filter(d => d.kind === SyntaxKind.SourceFile || d.kind === SyntaxKind.ModuleDeclaration)
      .map(d => this.resolve(d))
      .filter((d): d is Node => !!d);
    if (containers.length === 0) {
      return exports;
    }
    const compare = (a: number[], b: number[]): number =>
      a[0]! - b[0]! || a[1]! - b[1]! || a[2]! - b[2]!;
    /** Where the binder entered `x`: its container, then functions before the rest, then source position. */
    const entered = (x: TsSymbol): number[] | undefined => {
      let best: number[] | undefined;
      for (const handle of x.declarations) {
        const d = this.resolve(handle);
        const c = containers.findIndex(
          c => handle.path === c.getSourceFile().path && d && d.pos >= c.pos && d.end <= c.end
        );
        if (!d || c === -1) {
          continue;
        }
        const key = [c, d.kind === SyntaxKind.FunctionDeclaration ? 0 : 1, d.pos];
        if (!best || compare(key, best) < 0) {
          best = key;
        }
      }
      return best;
    };
    const keys = new Map(exports.map(x => [x, entered(x)]));
    const own = exports
      .filter(x => keys.get(x))
      .sort((x, y) => compare(keys.get(x)!, keys.get(y)!));
    const placed = new Set(own);
    const byName = new Map(exports.map(x => [x.name, x]));
    const out = [...own];
    for (const file of containers) {
      if (file.kind !== SyntaxKind.SourceFile) {
        continue;
      }
      for (const star of (file as SourceFile).statements) {
        if (!isExportDeclaration(star) || star.exportClause || !star.moduleSpecifier) {
          continue;
        }
        const target = this.symbolAt(star.moduleSpecifier);
        for (const y of target ? this.exportsOf(target) : []) {
          const x = byName.get(y.name);
          if (x && !placed.has(x)) {
            placed.add(x);
            out.push(x);
          }
        }
      }
    }
    return [...out, ...exports.filter(x => !placed.has(x))];
  }
  typeOfSymbol(sym: TsSymbol): Type | undefined {
    return this.once(`typeOfSymbol|${sym.id}`, () => this.checker.getTypeOfSymbol(sym));
  }
  /**
   * The type of each of `syms`, asked in one request. For a property or a parameter this is its type at its own
   * declaration: a checker narrows a symbol's type only where an identifier refers to it.
   */
  typesOfSymbols(syms: readonly TsSymbol[]): (Type | undefined)[] {
    const missing = syms.filter(sym => !this.answers.has(`typeOfSymbol|${sym.id}`));
    if (missing.length > 0) {
      this.checker
        .getTypeOfSymbol(missing)
        .forEach((type, i) => this.answers.set(`typeOfSymbol|${missing[i]!.id}`, type));
    }
    return syms.map(sym => this.answers.get(`typeOfSymbol|${sym.id}`) as Type | undefined);
  }
  typeOfSymbolAt(sym: TsSymbol, at: Node): Type {
    return this.once(`typeOfSymbolAt|${sym.id}|${nodeKey(at)}`, () =>
      this.checker.getTypeOfSymbolAtLocation(sym, at)
    );
  }
  typeAt(node: Node): Type | undefined {
    return this.once(`typeAt|${nodeKey(node)}`, () => this.checker.getTypeAtLocation(node));
  }
  declaredType(sym: TsSymbol): Type {
    return this.once(`declaredType|${sym.id}`, () => this.checker.getDeclaredTypeOfSymbol(sym));
  }
  propertyOf(type: Type, name: string): TsSymbol | undefined {
    return this.once(`propertyOf|${type.id}|${name}`, () =>
      this.checker.getPropertyOfType(type, name)
    );
  }
  properties(type: Type): readonly TsSymbol[] {
    return this.once(`properties|${type.id}`, () => this.checker.getPropertiesOfType(type));
  }
  indexInfos(type: Type): readonly IndexInfo[] {
    return this.once(`indexInfos|${type.id}`, () => this.checker.getIndexInfosOfType(type));
  }
  signatures(type: Type, kind: SignatureKind): readonly Signature[] {
    return this.once(`signatures|${type.id}|${kind}`, () =>
      this.checker.getSignaturesOfType(type, kind)
    );
  }
  returnType(s: Signature): Type | undefined {
    return this.once(`returnType|${s.id}`, () => this.checker.getReturnTypeOfSignature(s));
  }
  typeParameters(s: Signature): readonly TypeParameter[] {
    return this.once(`typeParameters|${s.id}`, () => s.getTypeParameters());
  }
  parameters(s: Signature): readonly TsSymbol[] {
    return this.once(`parameters|${s.id}`, () => s.getParameters());
  }
  /** `TypeParameter.getConstraint()`, which is its base constraint. */
  constraint(tp: TypeParameter): Type | undefined {
    return this.once(`constraint|${tp.id}`, () => this.checker.getBaseConstraintOfType(tp));
  }
  constantValue(node: Node): string | number | undefined {
    return this.once(`constantValue|${nodeKey(node)}`, () => this.checker.getConstantValue(node));
  }
  typeToString(type: Type, at?: Node, flags?: number): string {
    return this.once(`typeToString|${type.id}|${nodeKey(at)}|${flags}`, () =>
      this.checker.typeToString(type, at, flags)
    );
  }
  /**
   * `signatureToString(s, undefined, FORMAT)`, which the API does not have: the signature as a call signature
   * declaration, printed — as that function builds and prints it — without the semicolon that ends a declaration.
   *
   * One thing does not survive the trip. The node builder marks a tuple type to be printed on one line, and that mark
   * is an emit flag, which the API's encoding of a node does not carry — so the printer lays each tuple out one
   * element per line (`[\n    string,\n    V\n]`). Collapsing whitespace would leave that `[ string, V ]` where
   * `signatureToString` wrote `[string, V]`, so the line breaks inside a tuple's brackets are dropped first. Only a
   * tuple's brackets are followed or preceded by a line break: every other bracket the printer writes is laid out
   * on one line, and a line break inside a literal is printed escaped.
   */
  signatureToString(s: Signature): string {
    return this.once(`signatureToString|${s.id}`, () => {
      const decl = this.checker.signatureToSignatureDeclaration(
        s,
        SyntaxKind.CallSignature,
        undefined,
        SIGNATURE_FORMAT
      );
      return decl
        ? this.project.emitter
            .printNode(decl)
            .replace(/\[[^\S\n]*\n\s*/g, "[")
            .replace(/\s*\n\s*\]/g, "]")
            .replace(/;\s*$/, "")
        : "";
    });
  }
}

/**
 * `getCombinedModifierFlags`: a declaration's modifiers, with those of the statement a variable is declared in.
 */
function combinedModifierFlags(node: Node): ModifierFlags {
  let n: Node | undefined = node;
  while (n && isBindingElement(n)) {
    n = n.parent.parent;
  }
  const flagsOf = (x: Node): ModifierFlags =>
    (x as { modifierFlags?: ModifierFlags }).modifierFlags ?? ModifierFlags.None;
  let flags = flagsOf(n);
  if (n.kind === SyntaxKind.VariableDeclaration) {
    n = n.parent;
  }
  if (n && n.kind === SyntaxKind.VariableDeclarationList) {
    flags |= flagsOf(n);
    n = n.parent;
  }
  if (n && n.kind === SyntaxKind.VariableStatement) {
    flags |= flagsOf(n);
  }
  return flags;
}

/** A JSDoc tag, its name, and the declaration it is read from. */
interface TagInfo {
  name: string;
  tag: JSDocTag;
}

/**
 * The JSDoc tags of declarations, and the `@deprecated` text they give, as the language service gives them: each
 * declaration's own tags, or — for a class or interface member that has none — those of the member it overrides. The
 * API gives a symbol's tags only as rendered text, with each `{@link}` left as written; deciding what a link shows
 * needs the link resolved, so the tags are read from the syntax tree.
 */
class JsDoc {
  private readonly symbolTags = new Map<TsSymbol, TagInfo[]>();
  private readonly signatureTags = new Map<Signature, TagInfo[]>();
  private readonly accessorTags = new Map<string, TagInfo[]>();
  private readonly checker: Checker;
  constructor(checker: Checker) {
    this.checker = checker;
  }

  /** `Symbol.getJsDocTags`. */
  ofSymbol(sym: TsSymbol): TagInfo[] {
    let tags = this.symbolTags.get(sym);
    if (tags === undefined) {
      this.symbolTags.set(sym, []);
      tags = this.ofDeclarations(this.declarations(sym));
      this.symbolTags.set(sym, tags);
    }
    return tags;
  }

  /** `Signature.getJsDocTags`. */
  ofSignature(s: Signature): TagInfo[] {
    let tags = this.signatureTags.get(s);
    if (tags === undefined) {
      const decl = this.checker.resolve(s.declaration);
      tags = this.ofDeclarations(decl ? [decl] : []);
      this.signatureTags.set(s, tags);
    }
    return tags;
  }

  /** The text of the `@deprecated` tag among `tags`, links shown by their label; `false` when there is none. */
  deprecation(tags: readonly TagInfo[]): string | false {
    const found = tags.find(t => t.name === "deprecated");
    return found ? this.commentText(found.tag.comment) || "deprecated" : false;
  }

  private declarations(sym: TsSymbol): Node[] {
    return sym.declarations.map(d => this.checker.resolve(d)).filter((d): d is Node => !!d);
  }

  /** `getJsDocTagsOfDeclarations`. */
  private ofDeclarations(declarations: readonly Node[]): TagInfo[] {
    let tags = this.fromDeclarations(declarations);
    if (tags.length === 0 || declarations.some(d => this.hasInheritDoc(d))) {
      const seen = new Set<TsSymbol>();
      for (const declaration of declarations) {
        const inherited = this.fromBase(declaration, sym => {
          if (seen.has(sym)) {
            return undefined;
          }
          seen.add(sym);
          if (isGetAccessorDeclaration(declaration) || isSetAccessorDeclaration(declaration)) {
            return this.contextual(sym, declaration);
          }
          return sym.declarations.length === 1 ? this.ofSymbol(sym) : undefined;
        });
        if (inherited) {
          tags = [...inherited, ...tags];
        }
      }
    }
    return tags;
  }

  /** `JsDoc.getJsDocTagsFromDeclarations`: every tag, but none from a comment that only holds a `@typedef`. */
  private fromDeclarations(declarations: readonly Node[]): TagInfo[] {
    const infos: TagInfo[] = [];
    for (const declaration of new Set(declarations)) {
      const tags = getJSDocTags(declaration);
      if (
        tags.some(
          t => t.kind === SyntaxKind.JSDocTypedefTag || t.kind === SyntaxKind.JSDocCallbackTag
        ) &&
        !tags.some(
          t => t.kind === SyntaxKind.JSDocParameterTag || t.kind === SyntaxKind.JSDocReturnTag
        )
      ) {
        continue;
      }
      infos.push(...tags.map(tag => ({ name: tag.tagName.text, tag })));
    }
    return infos;
  }

  private hasInheritDoc(node: Node): boolean {
    return getJSDocTags(node).some(
      t => t.tagName.text === "inheritDoc" || t.tagName.text === "inheritdoc"
    );
  }

  /** `Symbol.getContextualJsDocTags`: an accessor's tags come from the base's accessor of the same kind. */
  private contextual(sym: TsSymbol, context: Node): TagInfo[] {
    for (const [is, kind] of [
      [isGetAccessorDeclaration, "get"],
      [isSetAccessorDeclaration, "set"]
    ] as const) {
      if (is(context)) {
        const key = `${sym.id}|${kind}`;
        let tags = this.accessorTags.get(key);
        if (tags === undefined) {
          this.accessorTags.set(key, []);
          tags = this.ofDeclarations(this.declarations(sym).filter(d => is(d)));
          this.accessorTags.set(key, tags);
        }
        if (tags.length > 0) {
          return tags;
        }
      }
    }
    return this.ofSymbol(sym);
  }

  /** `findBaseOfDeclaration`: `cb` on the same-named property of each type a member's class or interface extends. */
  private fromBase(
    declaration: Node,
    cb: (sym: TsSymbol) => TagInfo[] | undefined
  ): TagInfo[] | undefined {
    const owner =
      declaration.parent?.kind === SyntaxKind.Constructor
        ? declaration.parent.parent
        : declaration.parent;
    if (!owner) {
      return undefined;
    }
    const name = (declaration as { name?: Node }).name;
    const sym = name && this.checker.symbolAt(name);
    const isStatic = (combinedModifierFlags(declaration) & ModifierFlags.Static) !== 0;
    for (const superType of superTypeNodes(owner)) {
      const baseType = this.checker.typeAt(superType);
      if (!baseType || !sym) {
        continue;
      }
      const baseSymbol = baseType.getSymbol();
      const type =
        isStatic && baseSymbol ? (this.checker.typeOfSymbol(baseSymbol) ?? baseType) : baseType;
      const property = this.checker.propertyOf(type, sym.name);
      const found = property ? cb(property) : undefined;
      if (found !== undefined) {
        return found;
      }
    }
    return undefined;
  }

  /**
   * A tag's comment as the language service displays it, whitespace collapsed: a `{@link target | label}` shows its
   * label, or its target when it has none.
   */
  private commentText(comment: NodeArray<JSDocComment> | undefined): string {
    let out = "";
    for (const part of comment ?? []) {
      if (part.kind === SyntaxKind.JSDocText) {
        out += part.text;
        continue;
      }
      const { name, text } = this.linkParts(part);
      const shown = text.trim() || name.trim();
      out += shown ? "`" + shown + "`" : "";
    }
    return out.replace(/\s+/g, " ").trim();
  }

  /** `buildLinkParts`: what a link names, and the text it shows — all of it text when the name does not resolve. */
  private linkParts(link: JSDocComment): { name: string; text: string } {
    const target = "name" in link ? (link.name as Node | undefined) : undefined;
    if (!target) {
      return { name: "", text: link.text };
    }
    const sym = this.checker.symbolAt(target);
    const resolved = sym && this.target(sym);
    const suffix = linkNameEnd(link.text);
    const name = target.getText() + link.text.slice(0, suffix);
    const text = skipLinkSeparator(link.text.slice(suffix));
    if (resolved && (resolved.valueDeclaration ?? resolved.declarations[0])) {
      return { name, text };
    }
    const separator =
      suffix === 0 ||
      (link.text.charCodeAt(suffix) === 124 && name.charCodeAt(name.length - 1) !== 32)
        ? " "
        : "";
    return { name: "", text: name + separator + text };
  }

  /** `getSymbolTarget`: the symbol an alias stands for. */
  private target(sym: TsSymbol): TsSymbol {
    let next = sym;
    while (next.flags & SymbolFlags.Alias) {
      const aliased = this.checker.aliased(next);
      if (aliased === next) {
        break;
      }
      next = aliased;
    }
    return next;
  }
}

/** `getAllSuperTypeNodes`: what a class or interface extends and implements. */
function superTypeNodes(node: Node): readonly ExpressionWithTypeArguments[] {
  if (isInterfaceDeclaration(node)) {
    return (node.heritageClauses ?? []).flatMap(h =>
      h.token === SyntaxKind.ExtendsKeyword ? [...h.types] : []
    );
  }
  if (isClassDeclaration(node) || isClassExpression(node)) {
    const clauses = (node as ClassDeclaration).heritageClauses ?? [];
    const base = clauses.find(h => h.token === SyntaxKind.ExtendsKeyword)?.types[0];
    const implemented = clauses.flatMap(h =>
      h.token === SyntaxKind.ImplementsKeyword ? [...h.types] : []
    );
    return [...(base ? [base] : []), ...implemented];
  }
  return [];
}

/** `findLinkNameEnd`: where the name in a link's text ends — after `()`, a URL, or a type argument list. */
function linkNameEnd(text: string): number {
  let pos = text.indexOf("://");
  if (pos === 0) {
    while (pos < text.length && text.charCodeAt(pos) !== 124) {
      pos++;
    }
    return pos;
  }
  if (text.indexOf("()") === 0) {
    return 2;
  }
  if (text.charAt(0) === "<") {
    let brackets = 0;
    let i = 0;
    while (i < text.length) {
      if (text[i] === "<") {
        brackets++;
      }
      if (text[i] === ">") {
        brackets--;
      }
      i++;
      if (!brackets) {
        return i;
      }
    }
  }
  return 0;
}

/** `skipSeparatorFromLinkText`: a link's label without the `|` before it. */
function skipLinkSeparator(text: string): string {
  let pos = 0;
  if (text.charCodeAt(pos++) === 124) {
    while (pos < text.length && text.charCodeAt(pos) === 32) {
      pos++;
    }
    return text.slice(pos);
  }
  return text;
}

/** The program over `files`, compiled as a consumer of the package would compile it. */
function withPackageProgram<T>(
  files: readonly string[],
  cond: "node" | "browser",
  typeRoots: string[],
  use: (project: Project) => T
): T {
  const dir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), "documonster-api-dump-")));
  try {
    const tsconfig = path.join(dir, "tsconfig.json");
    fs.writeFileSync(
      tsconfig,
      JSON.stringify({
        compilerOptions: {
          strict: true,
          target: "esnext",
          module: "esnext",
          moduleResolution: "bundler",
          customConditions: cond === "browser" ? ["browser"] : [],
          skipLibCheck: true,
          noEmit: true,
          lib: ["esnext", "dom"],
          types: ["node"],
          typeRoots
        },
        files
      })
    );
    return withProject(tsconfig, dir, use);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

/**
 * The public API of the package at `root`, under one condition. `label` names the package in the record keys
 * (`documonster/excel`, `@documonster/mcp`); browser entries carry a ` [browser]` suffix.
 */
export function dumpApi(
  root: string,
  cond: "node" | "browser",
  label: string,
  typeRoots: string[],
  names: ApiNames = "published"
): ApiRecord {
  return dumpApis(root, cond, label, typeRoots, [names])[0]!;
}

/** {@link dumpApi} once for each of `names`, from one load of the program. */
export function dumpApis(
  root: string,
  cond: "node" | "browser",
  label: string,
  typeRoots: string[],
  names: readonly ApiNames[]
): ApiRecord[] {
  const files = entryFiles(root).filter(e => e.cond === cond);
  if (files.length === 0) {
    return names.map(() => ({}));
  }
  return withPackageProgram(
    files.map(e => e.file),
    cond,
    typeRoots,
    project => {
      const checker = new Checker(project);
      const jsDoc = new JsDoc(checker);
      const scan = scanDeclarations(root, files, checker, jsDoc);
      return names.map(n => walk(files, label, cond, checker, jsDoc, scan, n));
    }
  );
}

/** What every spelling of the record needs from the package's own declaration files. */
interface Scan {
  /** Type-like symbols by every name text could show them under. */
  byName: Map<string, Set<TsSymbol>>;
  /** The name each type is published under. */
  published: Map<TsSymbol, string>;
  /** The names declaration files import a module as a namespace under. */
  namespaceImports: Set<string>;
}

const TYPE_LIKE =
  SymbolFlags.Interface | SymbolFlags.TypeAlias | SymbolFlags.Class | SymbolFlags.Enum;

function scanDeclarations(
  root: string,
  files: readonly EntryFile[],
  checker: Checker,
  jsDoc: JsDoc
): Scan {
  const resolve = (sym: TsSymbol): TsSymbol =>
    sym.flags & SymbolFlags.Alias ? checker.aliased(sym) : sym;
  // A fetched release sits in a temporary directory, which the compiler may name by its real path.
  const roots = [...new Set([root, fs.realpathSync(root)])];
  const ownFiles = checker
    .sourceFileNames()
    .filter(f => roots.some(r => f.startsWith(r)) && !f.includes("/node_modules/"))
    .map(f => checker.sourceFile(f)!);
  // The name each type is published under. A type's declared name and its published name can differ (`FlowNode`
  // published as `MermaidFlowNode`), and a declaration file can name it under a third, the alias it was imported as
  // (`FlowNodeImpl`). Both releases are printed with the published name, so a rename that kept the type reads as the
  // same type and only a real change differs. A declared name published under two different names is ambiguous and
  // kept as it is.
  //
  // Type-like symbols by every name text could show them under: the name they were declared with, and any name a
  // declaration file imported them as. A name that stands for two different types is ambiguous in printed text.
  const byName = new Map<string, Set<TsSymbol>>();
  const note = (name: string, sym: TsSymbol): void => {
    (byName.get(name) ?? byName.set(name, new Set()).get(name)!).add(sym);
  };
  // A declaration file that imports a module as a namespace (`import type * as CsvTypes`) gets types printed under
  // it (`CsvTypes.TransformContext`); the qualifier is only the file's own name for the module.
  const namespaceImports = new Set<string>();
  /** Each name a declaration file declares or imports a type under, in order, and whether it declares it. */
  const named: { name: Identifier; declares: boolean }[] = [];
  for (const f of ownFiles) {
    f.forEachChild(function visit(n: Node): void {
      if (
        (isInterfaceDeclaration(n) ||
          isTypeAliasDeclaration(n) ||
          isClassDeclaration(n) ||
          isEnumDeclaration(n)) &&
        n.name
      ) {
        named.push({ name: n.name, declares: true });
      } else if (isImportSpecifier(n) || isExportSpecifier(n)) {
        named.push({ name: n.name as Identifier, declares: false });
      }
      if (isNamespaceImport(n)) {
        namespaceImports.add(n.name.text);
      }
      n.forEachChild(visit);
    });
  }
  const symbols = checker.symbolsAt(named.map(n => n.name));
  named.forEach(({ name, declares }, i) => {
    const sym = symbols[i];
    if (declares) {
      if (sym) {
        note(name.text, sym);
      }
    } else {
      const target = sym && resolve(sym);
      if (target && target.flags & TYPE_LIKE) {
        note(name.text, target);
      }
    }
  });
  // The name each type is published under, from the entries' own exports (a deprecated forward is not a publication).
  const published = new Map<TsSymbol, string>();
  for (const e of files) {
    const sf = checker.sourceFile(e.file);
    if (!sf) {
      continue;
    }
    for (const x of checker.exportsOf(checker.symbolAt(sf)!)) {
      const target = resolve(x);
      if (
        target.flags & TYPE_LIKE &&
        !jsDoc.deprecation(jsDoc.ofSymbol(x)) &&
        !published.has(target)
      ) {
        published.set(target, x.name);
      }
    }
  }
  return { byName, published, namespaceImports };
}

function walk(
  files: readonly EntryFile[],
  label: string,
  cond: "node" | "browser",
  checker: Checker,
  jsDoc: JsDoc,
  { byName, published, namespaceImports }: Scan,
  names: ApiNames
): ApiRecord {
  const out: ApiRecord = {};
  const resolve = (sym: TsSymbol): TsSymbol =>
    sym.flags & SymbolFlags.Alias ? checker.aliased(sym) : sym;
  // `"declared"` spells every type as it was declared instead, which is what tells a type newly published under a
  // prefixed name (`TransformEntryData` → `ArchiveTransformEntryData`) from a different type.
  const nameOf = (sym: TsSymbol): string =>
    names === "published" ? (published.get(sym) ?? sym.name) : sym.name;
  const textNames = new Map<string, string>();
  for (const [name, syms] of byName) {
    if (syms.size === 1) {
      const to = nameOf([...syms][0]!);
      if (to !== name) {
        textNames.set(name, to);
      }
    }
  }
  const qualifierRe = namespaceImports.size
    ? new RegExp("(?<![\\w$.])(?:" + [...namespaceImports].join("|") + ")\\.(?=[A-Za-z_$])", "g")
    : undefined;
  const textRe = textNames.size
    ? new RegExp("(?<![\\w$.])(" + [...textNames.keys()].join("|") + ")(?![\\w$]|\\??:)", "g")
    : undefined;
  /** Compiler-printed type text, with each type under its published name. */
  const print = (text: string): string => {
    const t = qualifierRe ? norm(text).replace(qualifierRe, "") : norm(text);
    return textRe ? t.replace(textRe, m => textNames.get(m)!) : t;
  };
  // Declaration text (a type alias's right-hand side, a heritage clause, a constraint) names types as the file
  // imported them, possibly qualified by a namespace import (`CsvTypes.ColumnConfig`). Resolve each reference and
  // print the type by its published name.
  const declText = (node: Node): string => {
    const sf = node.getSourceFile();
    const refs: { ref: Node; id: Node }[] = [];
    const visit = (n: Node): void => {
      const ref = isTypeReferenceNode(n)
        ? n.typeName
        : isExpressionWithTypeArguments(n)
          ? n.expression
          : undefined;
      if (ref) {
        const id = isQualifiedName(ref)
          ? ref.right
          : isPropertyAccessExpression(ref)
            ? ref.name
            : ref;
        refs.push({ ref, id });
      }
      n.forEachChild(visit);
    };
    visit(node);
    const symbols = checker.symbolsAt(refs.map(r => r.id));
    const edits: [number, number, string][] = [];
    refs.forEach(({ ref }, i) => {
      const sym = symbols[i];
      const target = sym && resolve(sym);
      if (target && target.flags & TYPE_LIKE) {
        const name = nameOf(target);
        if (name !== ref.getText(sf)) {
          edits.push([ref.getStart(sf), ref.getEnd(), name]);
        }
      }
    });
    let text = node.getText(sf);
    const base = node.getStart(sf);
    for (const [from, to, name] of edits.sort((x, y) => y[0] - x[0])) {
      text = text.slice(0, from - base) + name + text.slice(to - base);
    }
    return norm(text);
  };
  const hidden = (d: Node | undefined): boolean =>
    !!d && (combinedModifierFlags(d) & (ModifierFlags.Private | ModifierFlags.Protected)) !== 0;
  const symDep = (sym: TsSymbol): string | false => jsDoc.deprecation(jsDoc.ofSymbol(sym));
  const declarationOf = (sym: TsSymbol): Node | undefined =>
    checker.resolve(sym.valueDeclaration ?? sym.declarations[0]);
  const callSignatures = (t: Type): readonly Signature[] =>
    checker.signatures(t, SignatureKind.Call);
  const constructSignatures = (t: Type): readonly Signature[] =>
    checker.signatures(t, SignatureKind.Construct);

  function shapeOf(s: Signature, ctor: boolean): string {
    const tps = checker.typeParameters(s).map(tp => {
      const c = checker.constraint(tp);
      return (
        checker.typeToString(tp) +
        (c ? ` extends ${checker.typeToString(c, undefined, FORMAT)}` : "")
      );
    });
    const parameters = checker.parameters(s);
    const types = checker.typesOfSymbols(parameters);
    const params = parameters.map((p, i) => {
      const d = checker.resolve(p.valueDeclaration) as ParameterDeclaration | undefined;
      const t = types[i]!;
      const rest = d?.dotDotDotToken ? "..." : "";
      // `isOptionalParameter`: in a declaration file, a parameter is optional when it says so.
      const opt = d?.questionToken ? "?" : "";
      return `${rest}${opt}${checker.typeToString(t, undefined, FORMAT)}`;
    });
    return print(
      `${ctor ? "new " : ""}${tps.length ? `<${tps.join(", ")}>` : ""}(${params.join(", ")}) => ${checker.typeToString(checker.returnType(s)!, undefined, FORMAT)}`
    );
  }
  function signatures(
    type: Type,
    ctor: boolean
  ): { text: string; shape: string; dep: string | false }[] {
    const sigs = ctor ? constructSignatures(type) : callSignatures(type);
    return sigs.map(s => ({
      shape: shapeOf(s, ctor),
      text:
        ctor && s.declaration && hidden(checker.resolve(s.declaration))
          ? "private constructor — not constructible"
          : (ctor ? "new " : "") + print(checker.signatureToString(s)),
      dep: jsDoc.deprecation(jsDoc.ofSignature(s))
    }));
  }
  // A name whose every overload is deprecated is deprecated; one with some is a "deprecated call form".
  function depOf(
    list: { dep: string | false }[],
    fallback: string | false
  ): { deprecated: string | false; partial?: string } {
    const d = list.filter(s => s.dep);
    if (list.length === 0 || d.length === 0) {
      return { deprecated: fallback };
    }
    if (d.length === list.length) {
      return { deprecated: d[0]!.dep };
    }
    return { deprecated: false, partial: d[0]!.dep as string };
  }
  function typeParams(decl: Node | undefined): string {
    // `getEffectiveTypeParameterDeclarations`: a declaration file's type parameters are its own.
    const tps: readonly TypeParameterDeclaration[] =
      (decl as { typeParameters?: NodeArray<TypeParameterDeclaration> } | undefined)
        ?.typeParameters ?? [];
    if (!tps.length) {
      return "";
    }
    return "<" + tps.map(tp => declText(tp)).join(", ") + ">";
  }
  function put(entry: string, key: string, rec: ApiEntry): void {
    out[`${entry} :: ${key}`] = rec;
  }
  /** `symbolToString` of a property, which the API does not have: its name as its declaration writes it. */
  function memberName(p: TsSymbol): string {
    if (!p.name.startsWith("__@")) {
      return p.name;
    }
    for (const handle of p.declarations) {
      const name = (checker.resolve(handle) as Declaration & { name?: Node }).name;
      if (name) {
        return isComputedPropertyName(name) ? name.getText() : p.name;
      }
    }
    // A property a mapped type keys by a `unique symbol` has no declaration; it is named for the symbol.
    const known = /^__@([^@]+)@\d+$/.exec(p.name);
    return known ? `[${known[1]}]` : p.name;
  }
  function members(entry: string, prefix: string, type: Type, sep: string, at: Node): void {
    // What a type is beyond its named properties: its index signatures and, for an interface or an object type, its
    // own call and construct signatures. A change to any of these changes what code compiles against it.
    for (const info of checker.indexInfos(type)) {
      put(entry, `${prefix}${sep}[key: ${checker.typeToString(info.keyType)}]`, {
        kind: "index",
        sig:
          (info.isReadonly ? "readonly " : "") +
          print(checker.typeToString(info.valueType, at, FORMAT)),
        deprecated: false
      });
    }
    if (sep === ".") {
      for (const [kind, ctor] of [
        ["call", false],
        ["construct", true]
      ] as const) {
        const list = signatures(type, ctor);
        if (list.length) {
          put(entry, `${prefix}${sep}(${kind})`, {
            kind,
            sig: list.map(s => s.text).join("\n"),
            shape: list.map(s => s.shape).join("\n"),
            ...depOf(list, false)
          });
        }
      }
    }
    const properties = checker.properties(type);
    const types = checker.typesOfSymbols(properties);
    for (const [i, p] of properties.entries()) {
      if (p.name.startsWith("#")) {
        continue;
      }
      // A well-known symbol member (`[Symbol.asyncIterator]`) is public API like any other.
      const name = memberName(p);
      if (name.includes("__@")) {
        continue;
      }
      const d = declarationOf(p);
      if (hidden(d)) {
        continue;
      }
      const t = types[i]!;
      const opt = p.flags & SymbolFlags.Optional ? "?" : "";
      if (p.flags & SymbolFlags.Method && callSignatures(t).length) {
        const list = signatures(t, false);
        const dd = depOf(list, symDep(p));
        put(entry, prefix + sep + name + opt, {
          kind: "method",
          sig: list.map(s => s.text).join("\n"),
          shape: list.map(s => s.shape).join("\n"),
          ...dd
        });
      } else {
        const ro = d && combinedModifierFlags(d) & ModifierFlags.Readonly ? "readonly " : "";
        put(entry, prefix + sep + name + opt, {
          kind: "prop",
          sig: ro + print(checker.typeToString(t, at, FORMAT)),
          deprecated: symDep(p)
        });
      }
    }
  }
  function classLike(
    entry: string,
    name: string,
    ctorType: Type,
    at: Node,
    dep: string | false
  ): void {
    const ctors = signatures(ctorType, true);
    put(entry, name, {
      kind: "class",
      sig: ctors.map(s => s.text).join("\n"),
      shape: ctors.map(s => s.shape).join("\n"),
      ...depOf(ctors, dep)
    });
    const first = constructSignatures(ctorType)[0];
    if (first) {
      members(entry, name, checker.returnType(first)!, "#", at);
    }
    const statics = checker.properties(ctorType);
    const types = checker.typesOfSymbols(statics);
    for (const [i, p] of statics.entries()) {
      if (p.name === "prototype" || p.name.startsWith("__@") || hidden(declarationOf(p))) {
        continue;
      }
      const t = types[i]!;
      const list = signatures(t, false);
      put(entry, `${name}.${p.name}`, {
        kind: "static",
        sig: list.length
          ? list.map(s => s.text).join("\n")
          : print(checker.typeToString(t, at, FORMAT)),
        ...(list.length ? { shape: list.map(s => s.shape).join("\n") } : {}),
        ...depOf(list, symDep(p))
      });
    }
  }
  function visit(entry: string, name: string, sym0: TsSymbol): void {
    const sym = resolve(sym0);
    const aliasDep = sym0 !== sym ? symDep(sym0) : false;
    const decl = declarationOf(sym);
    if (!decl) {
      put(entry, name, { kind: "unknown", sig: "", deprecated: aliasDep });
      return;
    }
    const f = sym.flags;
    if (
      f & (SymbolFlags.ValueModule | SymbolFlags.NamespaceModule) &&
      !(f & (SymbolFlags.Class | SymbolFlags.Function | SymbolFlags.Enum))
    ) {
      put(entry, name, {
        kind: "namespace",
        sig: "",
        deprecated: aliasDep || symDep(sym)
      });
      for (const m of checker.exportsOf(sym)) {
        visit(entry, `${name}.${m.name}`, m);
      }
      return;
    }
    const baseDep = aliasDep || symDep(sym);
    if (f & SymbolFlags.Class) {
      classLike(entry, name, checker.typeOfSymbolAt(sym, decl), decl, baseDep);
      return;
    }
    if (f & SymbolFlags.Function) {
      const list = signatures(checker.typeOfSymbolAt(sym, decl), false);
      put(entry, name, {
        kind: "function",
        sig: list.map(s => s.text).join("\n"),
        shape: list.map(s => s.shape).join("\n"),
        ...depOf(list, aliasDep || (list.length === 1 ? symDep(sym) : false))
      });
      return;
    }
    if (f & SymbolFlags.Enum) {
      put(entry, name, { kind: "enum", sig: "", deprecated: baseDep });
      for (const m of checker.exportsOf(sym)) {
        put(entry, `${name}.${m.name}`, {
          kind: "enum-member",
          sig: JSON.stringify(
            checker.constantValue(checker.resolve(m.valueDeclaration) as EnumMember)
          ),
          deprecated: symDep(m)
        });
      }
      return;
    }
    let typeKey = name;
    if (f & SymbolFlags.Variable) {
      const t = checker.typeOfSymbolAt(sym, decl);
      if (constructSignatures(t).length) {
        classLike(entry, name, t, decl, baseDep);
      } else if (callSignatures(t).length) {
        const list = signatures(t, false);
        const fallback =
          aliasDep || (list.length === 1 || list.every(s => !s.dep) ? symDep(sym) : false);
        put(entry, name, {
          kind: "function",
          sig: list.map(s => s.text).join("\n"),
          shape: list.map(s => s.shape).join("\n"),
          ...depOf(list, fallback)
        });
      } else {
        put(entry, name, {
          kind: "const",
          sig: print(checker.typeToString(t, decl, FORMAT)),
          deprecated: baseDep
        });
      }
      typeKey = name + " (type)";
    }
    const declarations = sym.declarations.map(d => checker.resolve(d)!);
    if (f & SymbolFlags.Interface) {
      const idecl = declarations.find(isInterfaceDeclaration) ?? decl;
      const heritage = declarations.flatMap(d =>
        ((d as InterfaceDeclaration).heritageClauses ?? []).map(h => declText(h))
      );
      put(entry, typeKey, {
        kind: "interface",
        sig: (typeParams(idecl) + " " + heritage.join(" ")).trim(),
        deprecated: baseDep
      });
      if (typeKey === name) {
        members(entry, name, checker.declaredType(sym), ".", idecl);
      }
      return;
    }
    if (f & SymbolFlags.TypeAlias) {
      const d = declarations.find(isTypeAliasDeclaration)! as TypeAliasDeclaration;
      const t = checker.declaredType(sym);
      const printType = (x: Type): string =>
        print(checker.typeToString(x, undefined, FORMAT | TYPE_FORMAT_IN_TYPE_ALIAS));
      const resolved = t.isUnionType()
        ? t.getTypes().map(printType).sort().join(" | ")
        : printType(t);
      put(entry, typeKey, {
        kind: "type",
        sig: declText(d)
          .replace(/^export\s+/, "")
          .replace(/^declare\s+/, ""),
        resolved,
        tparams: typeParams(d),
        deprecated: baseDep
      });
      if (typeKey === name && t.flags & TypeFlags.Object && constructSignatures(t).length === 0) {
        const target = isTypeReferenceNode(d.type) ? checker.symbolAt(d.type.typeName) : undefined;
        const tsym = target && target.flags & SymbolFlags.Alias ? checker.aliased(target) : target;
        members(entry, name, t, tsym && tsym.flags & SymbolFlags.Class ? "#" : ".", d);
      }
      return;
    }
    if (!(f & SymbolFlags.Variable)) {
      put(entry, name, { kind: "other", sig: "", deprecated: baseDep });
    }
  }
  for (const e of files) {
    const sf = checker.sourceFile(e.file);
    if (!sf) {
      throw new Error(`api-changes: ${e.file} is missing — build the package first`);
    }
    const moduleSymbol = checker.symbolAt(sf)!;
    const entry = `${label}${e.sub === "." ? "" : e.sub.slice(1)}${cond === "browser" ? " [browser]" : ""}`;
    for (const x of checker.exportsOf(moduleSymbol)) {
      visit(entry, x.name, x);
    }
  }
  return out;
}
