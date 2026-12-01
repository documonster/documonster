/**
 * The TypeScript compiler, for the scripts that read code rather than build it: parsing JavaScript and TypeScript
 * into a syntax tree, and type-checking a program for its diagnostics.
 *
 * TypeScript 7 is a native binary, and its JavaScript API (`typescript/unstable/*`) talks to it over a pipe: a tree
 * is parsed by the compiler process and sent back whole, and every checker question is a round trip. Two things
 * follow, and both are what these helpers are for. There is no in-process `createSourceFile`, so text is parsed by
 * putting it in a program: a file of its own in a project of its own, written to a temporary directory. (The API can
 * serve a virtual file system instead, but each file the compiler reads from it is a call back into this process,
 * and that made the same parse several times slower.) And the cost is in the compiler process — loading a project,
 * encoding a tree to send — so text is parsed in batches, never a file at a time, and a large batch is spread over
 * several processes.
 */
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

import type { SourceFile } from "typescript/unstable/ast";
import { API } from "typescript/unstable/async";
import { API as SyncAPI } from "typescript/unstable/sync";
import type { Diagnostic, Project } from "typescript/unstable/sync";

export type { Project };

/**
 * What to parse: a file on disk, by its absolute path (its extension says what it is), or text, and whether it is
 * JavaScript or TypeScript.
 */
export type ParseInput =
  | { readonly fileName: string }
  | { readonly text: string; readonly kind: "js" | "ts" };

/** Compiler options for a parse-only program: no library, no resolution, nothing to check against. */
const PARSE_OPTIONS = { allowJs: true, noLib: true, noResolve: true, noEmit: true, types: [] };

/**
 * How many compiler processes a large parse is spread over, at most. One process answers one request at a time, and
 * encoding a tree to send is most of its work: the 1,192 shipped files of `src` take 4.2 s in one process, 2.2 s in
 * two and 1.2 s in four, and eight gain little more.
 */
const MAX_PROCESSES = Math.min(4, os.availableParallelism());

/**
 * The bytes of source worth a process of their own. Spreading a parse needs the asynchronous API, whose round trip
 * costs several times the synchronous one's — 830 one-line snippets take 1.0 s through it and 0.3 s without — so a
 * parse smaller than this stays in one process and on the synchronous API.
 */
const BYTES_PER_PROCESS = 2 * 1024 * 1024;

/** Parses in batches, through compiler processes it starts as it needs them. {@link Parser.close} ends them. */
export interface Parser {
  /** The syntax trees of `inputs`, in order — parsed together, and spread over processes when there is enough. */
  parse(inputs: readonly ParseInput[]): Promise<SourceFile[]>;
  close(): Promise<void>;
}

/** A parse-only project over `names`, written beside them as `config`. */
function writeParseProject(config: string, names: readonly string[]): void {
  fs.writeFileSync(config, JSON.stringify({ compilerOptions: PARSE_OPTIONS, files: names }));
}

function parsed(name: string, file: SourceFile | undefined): SourceFile {
  if (!file) {
    throw new Error(`typescript: the compiler did not parse ${name}`);
  }
  return file;
}

export function createParser(): Parser {
  let dir: string | undefined;
  /** The directory the parser's own files are written to: text to parse, and each batch's project. */
  const workDir = (): string =>
    (dir ??= fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), "documonster-parse-"))));
  let sync: SyncAPI | undefined;
  const processes: API[] = [];
  let projects = 0;
  const loaded = <P>(config: string, project: P | undefined): P => {
    if (!project) {
      throw new Error(`typescript: the compiler did not load the parse project ${config}`);
    }
    return project;
  };
  /** Parse `names` in one process, on the synchronous API. */
  const parseHere = (names: string[]): SourceFile[] => {
    sync ??= new SyncAPI({ cwd: workDir() });
    const config = path.join(workDir(), `${projects++}.tsconfig.json`);
    writeParseProject(config, names);
    const project = loaded(
      config,
      sync.updateSnapshot({ openProjects: [config] }).getProject(config)
    );
    return names.map(name => parsed(name, project.program.getSourceFile(name)));
  };
  /** Parse `names` in the `index`th of the processes a parse is spread over. */
  const parseIn = async (index: number, names: string[]): Promise<SourceFile[]> => {
    const api = (processes[index] ??= new API({ cwd: workDir() }));
    const config = path.join(workDir(), `${projects++}.tsconfig.json`);
    writeParseProject(config, names);
    const project = loaded(
      config,
      (await api.updateSnapshot({ openProjects: [config] })).getProject(config)
    );
    return Promise.all(
      names.map(async name => parsed(name, await project.program.getSourceFile(name)))
    );
  };
  let batches = 0;
  return {
    async parse(inputs) {
      const batch = path.join(workDir(), String(batches++));
      const names = inputs.map((input, i) => {
        if ("fileName" in input) {
          return input.fileName;
        }
        const name = path.join(batch, `${i}.${input.kind}`);
        fs.mkdirSync(batch, { recursive: true });
        fs.writeFileSync(name, input.text);
        return name;
      });
      const sizes = inputs.map(input =>
        "fileName" in input ? fs.statSync(input.fileName).size : input.text.length
      );
      const total = sizes.reduce((sum, size) => sum + size, 0);
      const count = Math.min(MAX_PROCESSES, Math.ceil(total / BYTES_PER_PROCESS));
      if (count <= 1) {
        return inputs.length === 0 ? [] : parseHere(names);
      }
      // Every process gets about the same number of bytes to parse, which is what its time follows.
      const shares = Array.from({ length: count }, () => ({ bytes: 0, indices: [] as number[] }));
      for (const i of [...names.keys()].sort((x, y) => sizes[y]! - sizes[x]!)) {
        const share = shares.reduce((least, s) => (s.bytes < least.bytes ? s : least));
        share.bytes += sizes[i]!;
        share.indices.push(i);
      }
      const trees: SourceFile[] = [];
      await Promise.all(
        shares.map(async ({ indices }, index) => {
          const files = await parseIn(
            index,
            indices.map(i => names[i]!)
          );
          indices.forEach((i, k) => (trees[i] = files[k]!));
        })
      );
      return trees;
    },
    async close() {
      sync?.close();
      await Promise.all(processes.map(api => api.close()));
      if (dir !== undefined) {
        fs.rmSync(dir, { recursive: true, force: true });
      }
    }
  };
}

/** Parse `inputs` with compiler processes of their own. */
export async function parseSources(inputs: readonly ParseInput[]): Promise<SourceFile[]> {
  const parser = createParser();
  try {
    return await parser.parse(inputs);
  } finally {
    await parser.close();
  }
}

/**
 * Load the project `tsconfig` describes and hand it to `use`, closing the compiler process afterwards. The project
 * is only valid inside `use`.
 */
export function withProject<T>(tsconfig: string, cwd: string, use: (project: Project) => T): T {
  const api = new SyncAPI({ cwd });
  try {
    const project = api.updateSnapshot({ openProjects: [tsconfig] }).getProject(tsconfig);
    if (!project) {
      throw new Error(`typescript: the compiler did not load ${tsconfig}`);
    }
    return use(project);
  } finally {
    api.close();
  }
}

/**
 * Every diagnostic a compile of `project` would report before emitting — the configuration's, the options', and
 * each file's syntax, binding and type errors — as `tsc --noEmit` reports them.
 */
export function preEmitDiagnostics(project: Project): Diagnostic[] {
  const program = project.program;
  const early = [
    ...program.getConfigFileParsingDiagnostics(),
    ...program.getProgramDiagnostics(),
    ...program.getSyntacticDiagnostics()
  ];
  // As `tsc` does: a program whose configuration or syntax is wrong is not checked. The semantic diagnostics
  // include the binder's.
  if (early.length > 0) {
    return early;
  }
  return [...program.getGlobalDiagnostics(), ...program.getSemanticDiagnostics()];
}

/** A diagnostic's message with its chain of explanations, each on a `newLine` indented by its depth. */
export function flattenDiagnosticMessage(d: Diagnostic, newLine: string, depth = 0): string {
  let text = depth > 0 ? newLine + "  ".repeat(depth) : "";
  text += d.text;
  for (const next of d.messageChain ?? []) {
    text += flattenDiagnosticMessage(next, newLine, depth + 1);
  }
  return text;
}
