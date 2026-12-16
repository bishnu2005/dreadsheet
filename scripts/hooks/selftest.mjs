#!/usr/bin/env node
// Self-test for the hook scripts. Feeds synthetic PreToolUse/PostToolUse events
// and checks exit codes. Run: node scripts/hooks/selftest.mjs
// Uses a temporary audit log so the real .kiro/hook-audit.log stays clean.
import { spawnSync } from "node:child_process";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const DIR = path.dirname(fileURLToPath(import.meta.url));

const write = (p, text) => ({ hook_event_name: "PreToolUse", tool_name: "fs_write", tool_input: { path: p, text } });
const replace = (p, oldStr, newStr) => ({
  hook_event_name: "PreToolUse",
  tool_name: "str_replace",
  tool_input: { path: p, oldStr, newStr },
});
const shell = (command) => ({ hook_event_name: "PreToolUse", tool_name: "execute_bash", tool_input: { command } });

const CASES = [
  // protect-properties
  ["protect-properties.mjs", write("tests/properties/ledger.prop.test.ts", "x"), 2],
  ["protect-properties.mjs", write(path.resolve(DIR, "../../tests/properties/a.ts"), "x"), 2],
  ["protect-properties.mjs", replace("tests/properties/a.prop.test.ts", "a", "b"), 2],
  ["protect-properties.mjs", write("tests/unit/a.test.ts", "x"), 0],
  ["protect-properties.mjs", shell("npx vitest run tests/properties > out.log"), 0],
  ["protect-properties.mjs", shell("npm run test:props && cat tests/properties/a.ts"), 0],
  ["protect-properties.mjs", shell("rm tests/properties/a.prop.test.ts"), 2],
  ["protect-properties.mjs", shell("sed -i '' 's/a/b/' tests/properties/a.ts"), 2],
  ["protect-properties.mjs", shell("echo x > tests/properties/a.ts"), 2],
  ["protect-properties.mjs", shell("git checkout -- tests/properties"), 2],
  // check-core-boundary (write)
  ["check-core-boundary.mjs", write("src/core/ledger.ts", 'import React from "react";'), 2],
  ["check-core-boundary.mjs", write("src/core/ledger.ts", 'import { x } from "next/navigation";'), 2],
  ["check-core-boundary.mjs", write("src/core/ledger.ts", 'import { readFile } from "node:fs/promises";'), 2],
  ["check-core-boundary.mjs", write("src/core/ledger.ts", "const w = window.innerWidth;"), 2],
  ["check-core-boundary.mjs", write("src/core/ledger.ts", "export const f = (d: File) => d;"), 2],
  ["check-core-boundary.mjs", write("src/core/ledger.ts", "const el = document.body;"), 2],
  ["check-core-boundary.mjs", write("src/core/ledger.ts", '// no window here\nconst msg = "File too large for document";'), 0],
  ["check-core-boundary.mjs", write("src/core/ledger.ts", 'import { HyperFormula } from "hyperformula";\nconst fileName = "a";'), 0],
  ["check-core-boundary.mjs", write("src/components/Grid.tsx", 'import React from "react";'), 0],
  ["check-core-boundary.mjs", replace("src/core/contracts.ts", "export const CONTRACTS_VERSION", 'import "react";\nexport const CONTRACTS_VERSION'), 2],
  // check-core-boundary (shell)
  ["check-core-boundary.mjs", shell("cat > src/core/x.ts <<'EOF'\nimport React from 'react'\nEOF"), 2],
  ["check-core-boundary.mjs", shell("sed -i '' 's/a/b/' src/core/contracts.ts"), 2],
  ["check-core-boundary.mjs", shell("cat src/core/contracts.ts"), 0],
  // guard-shell
  ["guard-shell.mjs", shell("rm -rf /"), 2],
  ["guard-shell.mjs", shell("sudo rm -fr ~"), 2],
  ["guard-shell.mjs", shell("rm -rf ."), 2],
  ["guard-shell.mjs", shell("rm -rf .next out"), 0],
  ["guard-shell.mjs", shell("git push --force origin main"), 2],
  ["guard-shell.mjs", shell("git push -f"), 2],
  ["guard-shell.mjs", shell("git push origin +main"), 2],
  ["guard-shell.mjs", shell("git push -u origin feature-fix"), 0],
  ["guard-shell.mjs", shell("git status && git reset --hard HEAD~1"), 2],
  ["guard-shell.mjs", shell("git reset --soft HEAD~1"), 0],
];

// Every case, the scan included, logs to a temporary file so a failure never writes the real audit log.
const env = { ...process.env, DREADSHEET_HOOK_AUDIT_LOG: path.join(tmpdir(), "dreadsheet-hook-selftest.log") };

let failed = 0;
for (const [script, event, expected] of CASES) {
  const result = spawnSync(process.execPath, [path.join(DIR, script)], {
    input: JSON.stringify(event),
    encoding: "utf8",
    env,
  });
  const ok = result.status === expected;
  if (!ok) failed++;
  const label = event.tool_input.command ?? `${event.tool_name} ${event.tool_input.path}`;
  console.log(`${ok ? "ok  " : "FAIL"} ${script} exit=${result.status} want=${expected} :: ${label.split("\n")[0]}`);
}

const scan = spawnSync(process.execPath, [path.join(DIR, "check-core-boundary.mjs"), "--scan"], {
  input: "{}",
  encoding: "utf8",
  env,
});
console.log(`${scan.status === 0 ? "ok  " : "FAIL"} check-core-boundary.mjs --scan on current src/core exit=${scan.status}`);
if (scan.status !== 0) failed++;

console.log(failed === 0 ? `all ${CASES.length + 1} hook cases pass` : `${failed} hook case(s) failed`);
process.exitCode = failed === 0 ? 0 : 1;
