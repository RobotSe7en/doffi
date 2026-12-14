import type { DocumentZipOptions } from "./document-zip.js";
import type { XlsxReadOptions } from "./xlsx/options.js";

const MiB = 1024 * 1024;

/** Native v3 import and editable export share one compressed-file ceiling.
 * Host-provided lower limits still take precedence. Generic ZIP readers keep
 * their independent, smaller defaults. */
export const DEFAULT_OFFICE_FILE_BYTES: number = 256 * MiB;

// DOCX and PPTX use the same document model. The part count also includes
// relationships, notes and embedded packages charged to the parent budget.
const documentLimits = {
  maxFileBytes: 128 * MiB,
  maxPackageBytes: 512 * MiB,
  maxNodes: 2_000_000,
  maxCssNodes: 1_000_000,
};

const nativeLimits = {
  docx: { ...documentLimits, maxFiles: 8192 },
  pptx: { ...documentLimits, maxFiles: 16_384 },
};

export const chunkedXlsxLimits: Required<Pick<XlsxReadOptions, "nativeLimits" | "workbookLimits">> = {
  nativeLimits: {
    maxZipBytes: DEFAULT_OFFICE_FILE_BYTES,
    maxPartBytes: 768 * MiB,
    maxPackageBytes: 1024 * MiB,
    maxSharedStrings: 2_000_000,
    maxSharedStringCodeUnits: 32 * MiB,
    maxXmlNodes: 64_000_000,
  },
  workbookLimits: { maxCells: 24_000_000, maxFormulas: 1_000_000 },
};

export function withNativeLimits<T extends DocumentZipOptions>(kind: "docx" | "pptx", options: T): T {
  return {
    ...options,
    maxZipBytes: options.maxZipBytes ?? DEFAULT_OFFICE_FILE_BYTES,
    limits: { ...nativeLimits[kind], ...options.limits },
  };
}
