import { DEFAULT_DOCUMENT_READ_LIMITS, DocumentError, normalizeCss, WorkbookKernelSession } from "@doffi/core";
import type { ChunkPackageStore } from "@doffi/core";
import { createWorkbookReadView, projectWorkbookDisplayMetadata } from "@doffi/core/internal";
import type { WorkbookDisplayMetadata, WorkbookReadView } from "@doffi/core/internal";
import { workbookAssetSource, type WorkbookAssetSource } from "./assets.js";
import { checkWindowCancellation } from "./window-source.js";

export interface WorkbookPrintSource {
  readonly snapshot: WorkbookDisplayMetadata;
  readonly view: WorkbookReadView;
  readonly assets: WorkbookAssetSource;
  readonly session?: WorkbookKernelSession;
}

/** One request pins every sheet, including nonprinted dependencies and
 * journal-only destinations. Loading sheets separately could evict a prior
 * sheet before calculation starts. */
export async function captureWorkbookPrintSource(session: WorkbookKernelSession, store: ChunkPackageStore, signal: AbortSignal): Promise<WorkbookPrintSource> {
  checkWindowCancellation(signal);
  const ids = new Set(session.getStyles().workbook.sheets.flatMap(sheet => sheet.tileIds));
  for (const id of session.changedRangeTileIds()) ids.add(id);
  await session.ensureChunksLoaded([...ids]);
  checkWindowCancellation(signal);
  const { workbook: shared, themeCss } = session.getStyles();
  const { documentId } = session.getManifest();
  const { revision, measurementColumnWidths } = session.store;
  for (const rich of shared.richTextCells ?? []) {
    if (!Array.isArray(rich?.runs) || rich.runs.some(run => typeof run?.text !== "string" ||
      run.cssClass !== undefined && typeof run.cssClass !== "string") || rich.runs.map(run => run.text).join("") !== rich.text)
      throw new DocumentError("InvalidDocument", "A rich cell projection disagrees with its text source.");
  }
  const css = normalizeCss(themeCss, "stylesheet", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
  const snapshot = projectWorkbookDisplayMetadata(shared, documentId, revision, css, { measurementColumnWidths });
  const view = createWorkbookReadView(session.store, { documentId, workbook: snapshot.workbook,
    untouched: (id, row, column) => WorkbookKernelSession.loadedCellVersion(session, id, row, column) === undefined });
  return { snapshot, view, assets: workbookAssetSource(snapshot, shared.assets, store), session };
}
