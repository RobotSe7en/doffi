import { projectDefinitions } from "./definitions.js";
import { DocumentError } from "../errors.js";
import type { ChunkStyleTokens } from "../chunk-package/schema.js";
import type { AssetStreamProvider, ChunkStore } from "../kernel/types.js";
import { validatePresentationSharedData } from "./schema.js";
import { presentationValue } from "./types.js";
import type { PresentationPackageStore, PresentationSharedData, PresentationStyles } from "./types.js";
export function presentationStore(store: ChunkStore & AssetStreamProvider): PresentationPackageStore {
    const target = store as Partial<PresentationPackageStore>;
    if (typeof target.writeManifest !== "function" || typeof target.readStyles !== "function" || typeof target.writeStyles !== "function")
        throw new DocumentError("UnsupportedFeature", "Presentation packages require manifest and shared-style persistence.");
    return store as PresentationPackageStore;
}
export function readPresentationStyles(tokens: ChunkStyleTokens, themeCss: string): PresentationStyles {
    return projectDefinitions(readPresentationBase(tokens, themeCss));
}
export function readPresentationBase(tokens: ChunkStyleTokens, themeCss: string): PresentationStyles {
    const extension = tokens.presentation;
    if (!extension || extension.format !== "doffi-presentation-chunks" || extension.version !== 1)
        throw new DocumentError("UnsupportedFormat", "Missing presentation v3 shared semantics.");
    validatePresentationSharedData(extension.data);
    return { tokens, themeCss, presentation: extension.data };
}
export function setPresentationStyles(tokens: ChunkStyleTokens, themeCss: string, presentation: PresentationSharedData): PresentationStyles {
    return { tokens: { ...tokens, presentation: { format: "doffi-presentation-chunks", version: 1, data: presentationValue(presentation) } }, themeCss, presentation };
}
