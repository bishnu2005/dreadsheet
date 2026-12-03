#!/usr/bin/env node
// Core boundary guard for src/core/ (see .kiro/steering/structure.md).
//
//   PreToolUse write : scans the content a write tool is about to produce.
//   PreToolUse shell : blocks shell commands that write into src/core/ (use write tools).
//   --scan           : PostToolUse; rescans every file under src/core/.
//
// Forbidden in src/core/: imports of react, react-dom, next, next/*, fs, node:fs;
// references to window, document, File.
import { existsSync, readdirSync, readFileSync } from "node:fs";
import path from "node:path";
import {
  ROOT,
  block,
  isInside,
  readEvent,
  resolveFromRoot,
  shellCommand,
  shellSegments,
  targetPaths,
  toolInput,
} from "./lib.mjs";

const HOOK = "check-core-boundary";
const CORE_DIR = "src/core";
const SOURCE_EXT = /\.(?:ts|tsx|mts|cts|js|jsx|mjs|cjs)$/;
const FORBIDDEN_MODULE = /^(?:react|react-dom|next)(?:\/|$)|^(?:node:)?fs(?:\/|$)/;
const FORBIDDEN_GLOBAL = /(?<![.\w$])(window|document|File)(?![\w$])|\bglobalThis\s*\.\s*(window|document|File)\b/g;
const IMPORT_PATTERNS = [
  /\b(?:import|export)\b[^;]*?\bfrom\s*(['"])([^'"]+)\1/g,
  /\bimport\s*(['"])([^'"]+)\1/g,
  /\bimport\s*\(\s*(['"])([^'"]+)\1\s*\)/g,
  /\brequire\s*\(\s*(['"])([^'"]+)\1\s*\)/g,
];

/**
 * Returns [codeWithoutComments, codeWithoutCommentsOrStrings].
 * String contents are blanked so messages like "File too large" are not flagged.
 */
function strip(source) {
  let noComments = "";
  let noStrings = "";
  let i = 0;
  while (i < source.length) {
    const ch = source[i];
    const next = source[i + 1];
    if (ch === "/" && next === "/") {
      while (i < source.length && source[i] !== "\n") i++;
      continue;
    }
    if (ch === "/" && next === "*") {
      const end = source.indexOf("*/", i + 2);
      i = end === -1 ? source.length : end + 2;
      noComments += " ";
      noStrings += " ";
      continue;
    }
    if (ch === "'" || ch === '"' || ch === "`") {
      let j = i + 1;
      while (j < source.length && source[j] !== ch) j += source[j] === "\\" ? 2 : 1;
      const literal = source.slice(i, j + 1);
      noComments += literal;
      noStrings += ch + " ".repeat(Math.max(0, literal.length - 2)) + ch;
      i = j + 1;
      continue;
    }
    noComments += ch;
    noStrings += ch;
    i++;
  }
  return [noComments, noStrings];
}

function findViolations(source) {
  const [code, bare] = strip(source);
  const problems = new Set();
  for (const pattern of IMPORT_PATTERNS) {
    for (const match of code.matchAll(pattern)) {
      if (FORBIDDEN_MODULE.test(match[2])) problems.add(`imports "${match[2]}"`);
    }
  }
  for (const match of bare.matchAll(FORBIDDEN_GLOBAL)) {
    problems.add(`references ${match[1] ?? match[2]}`);
  }
  return [...problems];
}

/** Content the write tool will leave on disk, as far as it can be predicted. */
function prospectiveContent(event, absPath) {
  const input = toolInput(event);
  const oldStr = input.oldStr ?? input.old_str;
  const newStr = input.newStr ?? input.new_str;
  if (typeof newStr === "string") {
    if (typeof oldStr === "string" && existsSync(absPath)) {
      const current = readFileSync(absPath, "utf8");
      return input.replace_all ? current.split(oldStr).join(newStr) : current.replace(oldStr, () => newStr);
    }
    return newStr;
  }
  for (const key of ["text", "content", "file_text", "contents"]) {
    if (typeof input[key] === "string") return input[key];
  }
  return null;
}

function walk(dir) {
  if (!existsSync(dir)) return [];
  return readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const full = path.join(dir, entry.name);
    return entry.isDirectory() ? walk(full) : SOURCE_EXT.test(entry.name) ? [full] : [];
  });
}

const SHELL_WRITE_INTO_CORE = [
  /(?:^|[^>&0-9])>>?\s*['"]?[^\s'"]*src\/core\//,
  /\btee\b[^|]*src\/core\//,
  /\b(?:sed|perl)\s+(?:-[a-zA-Z]*\s+)*-[a-zA-Z]*i\b.*src\/core\//,
  /\b(?:cp|mv|rsync|install)\b.*src\/core\/?(?:\S*)\s*$/,
];

const event = await readEvent();

if (process.argv.includes("--scan")) {
  const failures = walk(resolveFromRoot(CORE_DIR)).flatMap((file) =>
    findViolations(readFileSync(file, "utf8")).map((v) => `${path.relative(ROOT, file)} ${v}`),
  );
  if (failures.length > 0) {
    block(HOOK, event, `src/core boundary violated after shell command: ${failures.join("; ")}`);
  }
  process.exit(0);
}

const command = shellCommand(event);
if (command !== null) {
  for (const segment of shellSegments(command)) {
    if (SHELL_WRITE_INTO_CORE.some((re) => re.test(segment))) {
      block(HOOK, event, `write into src/core/ with Kiro write tools, not the shell: ${segment}`);
    }
  }
  process.exit(0);
}

for (const target of targetPaths(event)) {
  if (!isInside(target, CORE_DIR) || !SOURCE_EXT.test(target)) continue;
  const absPath = resolveFromRoot(target);
  const content = prospectiveContent(event, absPath);
  if (content === null) continue;
  const violations = findViolations(content);
  if (violations.length > 0) {
    block(HOOK, event, `${path.relative(ROOT, absPath)} ${violations.join(", ")}. src/core must stay framework- and DOM-free.`);
  }
}
process.exit(0);
