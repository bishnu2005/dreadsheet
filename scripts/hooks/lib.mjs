// Shared helpers for Kiro command hooks (.kiro/hooks/*.json).
// Hooks receive the event as JSON on STDIN. Exit code 2 blocks a PreToolUse call;
// STDERR is returned to the agent. Every block is appended to .kiro/hook-audit.log.
import { appendFileSync, mkdirSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

export const ROOT = path.resolve(fileURLToPath(new URL("../../", import.meta.url)));
// DREADSHEET_HOOK_AUDIT_LOG lets selftest.mjs log elsewhere.
export const AUDIT_LOG = process.env.DREADSHEET_HOOK_AUDIT_LOG ?? path.join(ROOT, ".kiro", "hook-audit.log");

/** Reads and parses the hook event from STDIN. Returns {} when absent or invalid. */
export async function readEvent() {
  if (process.stdin.isTTY) return {};
  const chunks = [];
  for await (const chunk of process.stdin) chunks.push(chunk);
  const raw = Buffer.concat(chunks).toString("utf8").trim();
  if (!raw) return {};
  try {
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === "object" ? parsed : {};
  } catch {
    return {};
  }
}

/** Tool input object, tolerant of field-name differences across Kiro surfaces. */
export function toolInput(event) {
  const input = event.tool_input ?? event.toolInput ?? event.input ?? {};
  return input && typeof input === "object" ? input : {};
}

/** Shell command string for shell tools, or null. */
export function shellCommand(event) {
  const input = toolInput(event);
  return typeof input.command === "string" ? input.command : null;
}

/** Every path-like string argument (path, file_path, sourcePath, paths[], ...). */
export function targetPaths(event) {
  const input = toolInput(event);
  const found = [];
  for (const [key, value] of Object.entries(input)) {
    if (!/path|file|target|destination|source/i.test(key)) continue;
    if (typeof value === "string") found.push(value);
    else if (Array.isArray(value)) found.push(...value.filter((v) => typeof v === "string"));
  }
  return found;
}

/** Absolute, normalized path relative to the repo root. */
export function resolveFromRoot(p) {
  return path.resolve(ROOT, p);
}

/** True when `p` is `dir` or inside it. Both are resolved from the repo root. */
export function isInside(p, dir) {
  const rel = path.relative(resolveFromRoot(dir), resolveFromRoot(p));
  return rel === "" || (!rel.startsWith("..") && !path.isAbsolute(rel));
}

/** Splits a shell command into simple segments on ; && || | and newlines. */
export function shellSegments(command) {
  return command
    .split(/\|\||&&|[;|\n]/)
    .map((s) => s.trim())
    .filter(Boolean);
}

export function audit(hookName, event, reason) {
  const line = [
    new Date().toISOString(),
    `[${hookName}]`,
    `event=${event.hook_event_name ?? "unknown"}`,
    `tool=${event.tool_name ?? "unknown"}`,
    reason.replace(/\s+/g, " "),
  ].join(" ");
  try {
    mkdirSync(path.dirname(AUDIT_LOG), { recursive: true });
    appendFileSync(AUDIT_LOG, `${line}\n`);
  } catch {
    // Auditing must never turn a block into an allow; ignore log failures.
  }
}

/** Logs the reason, prints it to STDERR for the agent, and exits with code 2. */
export function block(hookName, event, reason) {
  audit(hookName, event, reason);
  process.stderr.write(`BLOCKED by ${hookName}: ${reason}\n`);
  process.exit(2);
}
