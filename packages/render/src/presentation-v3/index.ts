export { PresentationV3Stage, mountPresentationV3Stage } from "./slide-stage.js";
export type { PresentationV3StageOptions } from "./slide-stage.js";
export { PresentationMediaScheduler } from "./media-scheduler.js";
export type { PresentationMediaSchedulerOptions, PresentationMediaLease } from "./media-scheduler.js";
export { PresentationThumbnailStrip, PresentationThumbnailCache, paintPresentationV3Thumbnail } from "./thumbnail-strip.js";
export type { PresentationThumbnailStripOptions } from "./thumbnail-strip.js";
export { PresentationV3SceneBuilder, presentationV3Geometry, presentationV3Text } from "./scene.js";
export type { PresentationV3Scene, PresentationV3SceneObject } from "./scene.js";

export { nextPresentationV3FontScale, growPresentationV3TextBox } from "./text-layout.js";
export type { PresentationV3TextMetrics } from "./text-layout.js";

export { planPresentationV3ChartThumbnail } from "./chart-thumbnail.js";
export type { PresentationV3ChartThumbnailPlan } from "./chart-thumbnail.js";

export { renderPresentationV3Print } from "./print-v3.js";
export type { PresentationV3PrintOptions, PresentationV3PrintDocument } from "./print-v3.js";

export { renderPresentationV3TextContent, isPresentationV3GeneratedNode, presentationV3FieldSourceText } from "./slide-painter.js";
