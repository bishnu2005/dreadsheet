/**
 * Batch mode in a script chunk of its own, loaded when a batch tab opens, so
 * the start page and the workbook editor do not carry it (the same pattern as
 * workspace-chunk.ts).
 */

/** The batch screen. A type only: importing it here as a value would put it in the start page. */
export type BatchView = typeof import("./BatchTab").default;

export async function loadBatch(): Promise<BatchView> {
  const { default: view } = await import("./BatchTab");
  return view;
}
