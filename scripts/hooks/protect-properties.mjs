#!/usr/bin/env node
// PreToolUse (write, shell): blocks changes to tests/properties/ unless the human
// has created .kiro/notes/UNLOCK_PROPERTIES. See .kiro/steering/tech.md rule 2.
import { existsSync } from "node:fs";
import path from "node:path";
import { ROOT, block, isInside, readEvent, shellCommand, shellSegments, targetPaths } from "./lib.mjs";

const HOOK = "protect-properties";
const PROTECTED_DIR = "tests/properties";
const UNLOCK_FILE = path.join(ROOT, ".kiro", "notes", "UNLOCK_PROPERTIES");

// Commands that create, change, move, or delete files.
const MUTATING_VERB =
  /^(?:\S+=\S*\s+)*(?:sudo\s+)?(?:rm|rmdir|mv|cp|touch|truncate|tee|chmod|chown|ln|install|rsync|unlink|dd|patch)\b/;
const MUTATING_ANYWHERE = [
  /\bsed\s+(?:-[a-zA-Z]*\s+)*-[a-zA-Z]*i/, // sed -i
  /\bperl\s+(?:-[a-zA-Z]*\s+)*-[a-zA-Z]*i/, // perl -i / -pi
  /\bgit\s+(?:checkout|restore|rm|mv|stash|apply|am|clean)\b/,
  /\s-delete\b/,
  /-exec\s+(?:rm|mv|sed|perl|tee)\b/,
  /\bnode\s+-e\b|\bpython3?\s+-c\b/,
];
const REDIRECT_INTO = /(?:^|[^>&0-9])>>?\s*['"]?[^\s'"]*tests\/properties/;

const event = await readEvent();
if (existsSync(UNLOCK_FILE)) process.exit(0);

const command = shellCommand(event);
if (command !== null) {
  if (REDIRECT_INTO.test(command)) {
    block(HOOK, event, `shell redirect into ${PROTECTED_DIR}/ is not allowed: ${command}`);
  }
  for (const segment of shellSegments(command)) {
    if (!segment.includes(PROTECTED_DIR)) continue;
    if (MUTATING_VERB.test(segment) || MUTATING_ANYWHERE.some((re) => re.test(segment))) {
      block(HOOK, event, `shell command would modify ${PROTECTED_DIR}/: ${segment}`);
    }
  }
  process.exit(0);
}

for (const target of targetPaths(event)) {
  if (isInside(target, PROTECTED_DIR)) {
    block(
      HOOK,
      event,
      `${path.relative(ROOT, path.resolve(ROOT, target))} is protected. Fix the code, not the property. ` +
        `A human must create .kiro/notes/UNLOCK_PROPERTIES to allow edits.`,
    );
  }
}
process.exit(0);
