// Copies the golden workbooks from fixtures/ to public/fixtures/ so the static
// export can serve them for the fixture picker. Runs before `next dev` and
// `next build` (npm `predev` / `prebuild`). public/fixtures/ is generated and
// git-ignored; fixtures/ stays the only source of truth.
import { copyFile, mkdir, readdir, rm } from "node:fs/promises";
import path from "node:path";

const root = process.cwd();
const source = path.join(root, "fixtures");
const target = path.join(root, "public", "fixtures");

const names = (await readdir(source)).filter((name) => name.toLowerCase().endsWith(".xlsx")).sort();
await rm(target, { recursive: true, force: true });
await mkdir(target, { recursive: true });
for (const name of names) await copyFile(path.join(source, name), path.join(target, name));
console.log(`copy-fixtures: ${names.length} workbook(s) -> public/fixtures/`);
