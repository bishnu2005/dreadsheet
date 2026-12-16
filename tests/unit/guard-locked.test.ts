/**
 * The CI guard for locked files (scripts/ci/guard-locked.mjs), run as GitHub Actions runs it: in a fresh clone, which
 * holds only commits some branch still reaches. A pushed commit that was amended or rebased away is not among them.
 */
import { spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, beforeEach, describe, expect, it } from "vitest";

const GUARD = fileURLToPath(new URL("../../scripts/ci/guard-locked.mjs", import.meta.url));
const LOCKED = "tests/properties/ledger.prop.test.ts";

let root = "";
let work = "";

/** The environment without the runner's own Git and GitHub settings, so the result is the same everywhere. */
function cleanEnv(extra: Readonly<Record<string, string>> = {}): NodeJS.ProcessEnv {
  const inherited = Object.entries(process.env).filter(([name]) => !/^(?:GIT_|GITHUB_|BEFORE$|DEFAULT_BRANCH$)/.test(name));
  const person = { GIT_AUTHOR_NAME: "t", GIT_AUTHOR_EMAIL: "t@example.com", GIT_COMMITTER_NAME: "t", GIT_COMMITTER_EMAIL: "t@example.com" };
  return { ...Object.fromEntries(inherited), NODE_ENV: "test", GIT_CONFIG_NOSYSTEM: "1", GIT_CONFIG_GLOBAL: path.join(root, "gitconfig"), ...person, ...extra };
}

function git(cwd: string, ...args: string[]): string {
  const result = spawnSync("git", args, { cwd, encoding: "utf8", env: cleanEnv() });
  if (result.status !== 0) throw new Error(`git ${args.join(" ")}: ${result.stderr}`);
  return result.stdout.trim();
}

function write(file: string, text: string): void {
  const target = path.join(work, file);
  mkdirSync(path.dirname(target), { recursive: true });
  writeFileSync(target, text);
}

/** Commits everything in the work folder and returns the new commit. */
function commit(message: string, ...flags: string[]): string {
  git(work, "add", "-A");
  git(work, "commit", "-q", "-m", message, ...flags);
  return git(work, "rev-parse", "HEAD");
}

/** The guard's exit code and output for a push of `branch` whose last pushed commit was `before`. */
function push(branch: string, before: string): { readonly status: number | null; readonly output: string } {
  const clone = path.join(mkdtempSync(path.join(root, "ci-")), "repo");
  git(root, "clone", "-q", "--no-local", "--branch", branch, work, clone);
  const env = cleanEnv({ GITHUB_EVENT_NAME: "push", GITHUB_REF: `refs/heads/${branch}`, GITHUB_SHA: git(clone, "rev-parse", "HEAD"), DEFAULT_BRANCH: "main", BEFORE: before });
  const result = spawnSync(process.execPath, [GUARD], { cwd: clone, encoding: "utf8", env });
  return { status: result.status, output: `${result.stdout}${result.stderr}` };
}

beforeEach(() => {
  root = mkdtempSync(path.join(tmpdir(), "guard-locked-"));
  work = path.join(root, "work");
  mkdirSync(work);
  writeFileSync(path.join(root, "gitconfig"), "");
  git(work, "init", "-q", "-b", "main");
  write(LOCKED, "original\n");
  write("src/a.ts", "1\n");
  commit("start");
  git(work, "checkout", "-q", "-b", "feat");
});

afterEach(() => rmSync(root, { recursive: true, force: true, maxRetries: 5 }));

describe("guard for locked files, on a push", () => {
  it("passes a clean change and fails one that touches a locked file", () => {
    write("src/a.ts", "2\n");
    const first = commit("clean");
    expect(push("feat", "0".repeat(40)).status).toBe(0);
    write(LOCKED, "weaker\n");
    commit("edit a property");
    const result = push("feat", first);
    expect(result.status).toBe(1);
    expect(result.output).toContain(LOCKED);
  });

  it("checks the whole branch when the last pushed commit was amended away", () => {
    write("src/a.ts", "2\n");
    const replaced = commit("clean");
    write("src/a.ts", "3\n");
    commit("clean, again", "--amend");
    const clean = push("feat", replaced);
    expect(clean.output).toContain("origin/main...HEAD");
    expect(clean.status).toBe(0);

    write(LOCKED, "weaker\n");
    commit("clean, again", "--amend");
    expect(push("feat", replaced).status).toBe(1);
  });

  it("does not pass a rewritten default branch unchecked", () => {
    git(work, "checkout", "-q", "main");
    write("src/a.ts", "2\n");
    const replaced = commit("clean");
    write(LOCKED, "weaker\n");
    commit("rewritten", "--amend");
    const result = push("main", replaced);
    expect(result.status).toBe(2);
    expect(result.output).toContain("Check this push by hand");
  });

  it("fails when the hook log is committed", () => {
    write(".kiro/hook-audit.log", "x\n");
    commit("log");
    expect(push("feat", "0".repeat(40)).status).toBe(1);
  });
});
