import { readdir } from "node:fs/promises";
import path from "node:path";
import DreadSheetApp from "@/components/DreadSheetApp";

/**
 * Runs at build time (static export). Lists the golden workbooks that
 * `scripts/copy-fixtures.mjs` copied into public/fixtures/ for the picker.
 */
async function bundledFixtures(): Promise<string[]> {
  try {
    const names = await readdir(path.join(process.cwd(), "public", "fixtures"));
    return names.filter((name) => name.toLowerCase().endsWith(".xlsx")).sort();
  } catch {
    return [];
  }
}

export default async function Home() {
  return <DreadSheetApp fixtures={await bundledFixtures()} />;
}
