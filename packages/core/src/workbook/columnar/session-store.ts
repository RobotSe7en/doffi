import type { ChunkManifest } from "../../chunk-package/schema.js";
import { DocumentError } from "../../errors.js";
import { ColumnarWorkbookStore } from "./columnar-store.js";
import type { WorkbookRangeJournal } from "./range-journal.js";
import type { WorkbookSharedData } from "./types.js";

/** A session's saved sheet descriptors can lag range publication and undo.
 * Keep the live directory off the public standalone store and out of DWT2. */
interface TileDirectory {
  readonly formulas: Pick<import("./formula-engine.js").WorkbookFormulaEngine,
    "publicationRevision" | "topologyRevision" | "cacheState" | "workbook" | "references">;
  readonly chunks: ChunkManifest["chunkIndex"];
  readonly pendingCellTiles: ReadonlySet<string>;
  readonly pendingTileGeneration: number;
  readonly journal: Pick<WorkbookRangeJournal, "generation" | "tileIds" | "has">;
}

export class SessionColumnarStore extends ColumnarWorkbookStore {
  #directory: TileDirectory | undefined;

  constructor(shared: WorkbookSharedData, directory: TileDirectory, previous?: ColumnarWorkbookStore) {
    super(shared, previous?.maximumDigitWidthPx, previous?.minimumRowHeightPx, previous?.useNormalRowHeight);
    this.#directory = directory;
  }

  get activeDirectory(): TileDirectory {
    if (!this.#directory) throw new DocumentError("RevisionConflict", "The workbook store has been replaced or closed.");
    return this.#directory;
  }

  retire(): void {
    this.#directory = undefined;
    this.evictionVersion++;
  }
}
