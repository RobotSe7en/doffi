import type { ContentDocumentMetadata, ContextStyle, DeepReadonly, DocumentNode } from "@doffi/core";
export type LayoutNode = Pick<DocumentNode, "nodeId" | "tagName" | "attributes" | "text" | "parentNodeId">;

/** Only the node lookup and scoped styles of the mounted chunk are available during layout. */
export interface LayoutSource {
  getNode(id: string): LayoutNode | undefined;
  snapshot(): {
    readonly html: string;
    readonly metadata: DeepReadonly<ContentDocumentMetadata>;
    readonly styles: readonly DeepReadonly<ContextStyle>[];
  };
}
