#!/usr/bin/env node
// PreToolUse (shell): blocks destructive commands.
// - recursive rm of /, ~, $HOME, ., .., or *
// - git push --force / -f / --force-with-lease / +refspec
// - git reset --hard
import { block, readEvent, shellCommand, shellSegments } from "./lib.mjs";

const HOOK = "guard-shell";
const DANGEROUS_RM_TARGETS = new Set(["/", "/*", "~", "~/", "~/*", "$HOME", "$HOME/", "${HOME}", "${HOME}/", ".", "./", "..", "../", "*"]);
const GIT_PREFIX = String.raw`\bgit\b(?:\s+-[Cc]\s+\S+)*`;
const FORCE_PUSH = new RegExp(`${GIT_PREFIX}\\s+push\\b.*?(?:\\s--force(?:-with-lease|-if-includes)?\\b|\\s-[a-zA-Z]*f[a-zA-Z]*\\b|\\s\\+\\S+)`);
const HARD_RESET = new RegExp(`${GIT_PREFIX}\\s+reset\\b.*\\s--hard\\b`);

function unquote(token) {
  return token.replace(/^(['"])(.*)\1$/, "$2");
}

function dangerousRm(segment) {
  const match = segment.match(/(?:^|\s)(?:sudo\s+)?rm\s+(.*)$/);
  if (!match) return false;
  const args = match[1].split(/\s+/).filter(Boolean).map(unquote);
  const recursive = args.some((a) => /^-[a-zA-Z]*[rR]/.test(a) || a === "--recursive");
  if (args.includes("--no-preserve-root")) return true;
  return recursive && args.some((a) => DANGEROUS_RM_TARGETS.has(a));
}

const event = await readEvent();
const command = shellCommand(event);
if (command === null) process.exit(0);

for (const segment of shellSegments(command)) {
  if (dangerousRm(segment)) block(HOOK, event, `recursive rm of a root, home, or workspace path: ${segment}`);
  if (FORCE_PUSH.test(segment)) block(HOOK, event, `force push is not allowed: ${segment}`);
  if (HARD_RESET.test(segment)) block(HOOK, event, `git reset --hard is not allowed: ${segment}`);
}
process.exit(0);
