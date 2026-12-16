#!/usr/bin/env node
/**
 * CI guard for locked files (Phase 0 P1-4). Fails when a change modifies,
 * adds, or deletes anything under tests/properties/, or when
 * .kiro/hook-audit.log is committed.
 *
 *   node scripts/ci/guard-locked.mjs [base]
 *
 * The range checked:
 * - `base` when given (e.g. origin/main): base...HEAD, the changes of HEAD since it left base;
 * - pull_request (GITHUB_EVENT_NAME): origin/$GITHUB_BASE_REF...HEAD;
 * - push: $BEFORE..$GITHUB_SHA, or origin/$DEFAULT_BRANCH...HEAD for a new branch and for a branch whose last
 *   pushed commit was replaced (amended or rebased): nothing holds that commit any more, so a CI checkout lacks it;
 * - otherwise: no range, so only the tracked-file check runs.
 *
 * Plain Node and git, so it runs the same on Windows, macOS, and Linux.
 * Exit 0 passes, 1 fails the check, 2 means git could not answer, or the default branch itself was rewritten.
 */
import { spawnSync } from "node:child_process";

const LOCKED_DIR = "tests/properties";
const AUDIT_LOG = ".kiro/hook-audit.log";

function git(args) {
  const result = spawnSync("git", args, { encoding: "utf8" });
  if (result.status !== 0) {
    console.error(`guard-locked: git ${args.join(" ")} failed: ${(result.stderr || result.error?.message || "").trim()}`);
    process.exit(2);
  }
  return result.stdout.split(/\r?\n/).filter((line) => line !== "");
}

const ZERO = /^0+$/;

function hasCommit(sha) {
  return spawnSync("git", ["cat-file", "-e", `${sha}^{commit}`]).status === 0;
}

function range() {
  const explicit = process.argv[2];
  if (explicit !== undefined) return `${explicit}...HEAD`;
  const event = process.env.GITHUB_EVENT_NAME;
  if (event === "pull_request" && process.env.GITHUB_BASE_REF) return `origin/${process.env.GITHUB_BASE_REF}...HEAD`;
  if (event === "push") {
    const before = process.env.BEFORE ?? "";
    const after = process.env.GITHUB_SHA ?? "HEAD";
    const isNewBranch = before === "" || ZERO.test(before);
    if (!isNewBranch && hasCommit(before)) return `${before}..${after}`;
    const fallback = process.env.DEFAULT_BRANCH;
    if (fallback && process.env.GITHUB_REF !== `refs/heads/${fallback}`) return `origin/${fallback}...HEAD`;
    if (!isNewBranch) {
      console.error(`guard-locked: the last pushed commit ${before} was replaced, and there is no other branch to compare with. Check this push by hand.`);
      process.exit(2);
    }
  }
  return undefined;
}

git(["rev-parse", "--git-dir"]);
const problems = [];

if (git(["ls-files", "--", AUDIT_LOG]).length > 0) {
  problems.push(`${AUDIT_LOG} is committed. It is a machine-local log: remove it with "git rm --cached ${AUDIT_LOG}".`);
}

const checked = range();
if (checked !== undefined) {
  const changed = git(["diff", "--name-status", "--no-renames", checked, "--", `${LOCKED_DIR}/`]);
  if (changed.length > 0) {
    problems.push(
      `${LOCKED_DIR}/ is locked and this change touches it (${checked}):\n` +
        changed.map((line) => `  ${line.replace(/\t/g, " ")}`).join("\n") +
        "\nFix the code, not the property. Changes here need the owner's explicit approval.",
    );
  }
  // Commits that add or change the log; the commit that stops tracking it (a deletion) is the fix, not a problem.
  if (git(["log", "--diff-filter=d", "--format=%h", checked, "--", AUDIT_LOG]).length > 0) {
    problems.push(`${AUDIT_LOG} was committed in ${checked}. Remove it from history before merging.`);
  }
}

if (problems.length > 0) {
  for (const problem of problems) console.error(`::error::${problem.split("\n")[0]}\n${problem}`);
  process.exit(1);
}
console.log(`guard-locked: OK (${checked ?? "no range; tracked files only"}): ${LOCKED_DIR}/ unchanged, ${AUDIT_LOG} not committed.`);
