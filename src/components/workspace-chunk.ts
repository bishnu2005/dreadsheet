/**
 * The workbook editor (WorkbookWorkspace: grid, inspector, rules) in a script
 * chunk of its own, so the start page neither downloads nor runs it before a
 * workbook opens. It loads on the way to opening one (hover, focus, or a drag
 * over the window) or, at the latest, when a workbook tab opens. Loading a
 * chunk runs a script, never `fetch`, so it works under `connect-src 'none'`.
 */

/** The editor component. A type only: importing it here as a value would put it back in the start page. */
export type WorkspaceView = typeof import("./WorkbookWorkspace").default;

export async function loadWorkspace(): Promise<WorkspaceView> {
  const { default: view } = await import("./WorkbookWorkspace");
  return view;
}

/** Starts loading the editor ahead of time. A failure is reported when a workbook opens, which tries again. */
export function preloadWorkspace(): void {
  loadWorkspace().catch(() => undefined);
}
