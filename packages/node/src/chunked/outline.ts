import { DocumentError, decodeChunkManifest, readWordStyles, readPresentationStyles, readWorkbookV3Styles } from "@doffi/core";
import type { ChunkPackageStore, ChunkManifest } from "@doffi/core";
export interface DocumentChunkSummary {
    readonly chunkId: string;
    readonly byteLength?: number;
    readonly label?: string;
    readonly nodeIds?: readonly string[];
    readonly sectionIndex?: number;
    readonly rowCount?: number;
    readonly columnCount?: number;
}
export interface DocumentOutlineNode {
    readonly nodeId: string;
    readonly chunkId: string;
    readonly title: string;
    readonly level: number;
    readonly children: readonly DocumentOutlineNode[];
}
export interface DocumentOutlineResult {
    readonly documentId: string;
    readonly kind: ChunkManifest["kind"];
    readonly versionVector: ChunkManifest["versionVector"];
    readonly outline: ChunkManifest["outline"];
    readonly outlineTree?: readonly DocumentOutlineNode[];
    readonly chunks: readonly DocumentChunkSummary[];
    readonly sections?: readonly {
        readonly sectionId: string;
        readonly index: number;
    }[];
    readonly slides?: readonly {
        readonly slideId: string;
        readonly chunkId: string;
        readonly index: number;
    }[];
    readonly sheets?: readonly {
        readonly sheetId: string;
        readonly name: string;
        readonly rowCount: number;
        readonly columnCount: number;
        readonly chunkIds: readonly string[];
    }[];
}
/** Outline reads only the manifest and shared style catalog. No body, media,
 * kernel, renderer, digest or room is created by this function. */
export async function readDocumentOutline(store: Pick<ChunkPackageStore, "readManifest" | "readStyles">): Promise<DocumentOutlineResult> {
    const manifest = decodeChunkManifest(await store.readManifest()), { tokens, themeCss } = await store.readStyles();
    const summary = (chunkId: string): DocumentChunkSummary => { const entry = manifest.chunkIndex[chunkId]; if (!entry)
        throw new DocumentError("InvalidDocument", "The document catalog references an unindexed chunk."); return entry.byteLength === undefined ? { chunkId } : { chunkId, byteLength: entry.byteLength }; };
    for (const heading of manifest.outline)
        if (!manifest.chunkIndex[heading.chunkId])
            throw new DocumentError("InvalidDocument", "A document outline entry references an unindexed chunk.");
    const common = { documentId: manifest.documentId, kind: manifest.kind, versionVector: manifest.versionVector, outline: manifest.outline };
    if (manifest.kind === "document") {
        const { word } = readWordStyles(tokens, themeCss);
        const roots: DocumentOutlineNode[] = [], stack: {
            level: number;
            children: DocumentOutlineNode[];
        }[] = [{ level: -1, children: roots }];
        for (const heading of manifest.outline) {
            while (stack.length > 1 && stack[stack.length - 1]!.level >= heading.level)
                stack.pop();
            const children: DocumentOutlineNode[] = [], node = { ...heading, children };
            stack[stack.length - 1]!.children.push(node);
            stack.push({ level: heading.level, children });
        }
        return { ...common, outlineTree: roots, chunks: word.chunks.map(chunk => ({ ...summary(chunk.chunkId), nodeIds: chunk.topNodeIds, ...(chunk.sectionIndex === undefined ? {} : { sectionIndex: chunk.sectionIndex }) })), sections: word.metadata.sections.map((section, index) => ({ sectionId: section.sectionId, index })) };
    }
    if (manifest.kind === "presentation") {
        const { presentation } = readPresentationStyles(tokens, themeCss);
        const slides = presentation.slides.filter(slide => !slide.deleted).sort((a, b) => a.position < b.position ? -1 : a.position > b.position ? 1 : a.chunkId < b.chunkId ? -1 : 1);
        return { ...common, chunks: slides.map((slide, index) => ({ ...summary(slide.chunkId), label: slide.slideId, index, nodeIds: [slide.rootNodeId] })), slides: slides.map((slide, index) => ({ slideId: slide.slideId, chunkId: slide.chunkId, index })) };
    }
    const workbook = readWorkbookV3Styles(tokens);
    for (const sheet of workbook.sheets)
        for (const id of sheet.tileIds)
            if (!manifest.chunkIndex[id])
                throw new DocumentError("InvalidDocument", "A sheet catalog references an unindexed Tile.");
    return { ...common, chunks: Object.keys(manifest.chunkIndex).map(summary), sheets: workbook.sheets.map(sheet => ({ sheetId: sheet.sheetId, name: sheet.name, rowCount: sheet.rowCount, columnCount: sheet.columnCount, chunkIds: sheet.tileIds })) };
}
export type DocumentOutlineKind = ChunkManifest["kind"];
