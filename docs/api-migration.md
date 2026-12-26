# API 迁移对照

适用于从 `2e188f89` 更新的工作区消费者。从 `0.1.0` 的 `b8e6eea5` 升级时，重点核对工作簿的 ZIP 选项和托管打印桥接。当前工作区版本为 `0.1.0`（各包仍保持 `private: true`），没有旧名兼容层。先替换导入，再核对同名类型与生命周期，最后重新构建 Worker 和宿主。

## 需要改调用的地方

| 原用法 | 新用法 | 宿主注意事项 |
| --- | --- | --- |
| `createWordDocument(options)` 或 `createPresentation(options)` 后手动拆包 | `await createWordDocument(store, options)` 或 `await createPresentation(store, options)` | 传入新存储，成功返回已写入的 `ChunkManifest`。示例见[会话](document-session.md) |
| `openDocument`、HTML 树捕获、手工 chunk plan | [原生导入](office-codecs.md)或直接创建，再打开格式会话 | HTML 中间表示、模型验证器和编译计划限包间实现使用 |
| HTML 工作簿、公式桥、筛选和样式读取辅助 | `WorkbookPackageStore` 和 `createWorkbookKernelSession` | 仅坐标用 `WorkbookRange`，完整范围用 `WorkbookSheetRange`。元数据用 `WorkbookSheet`，列式描述用 `WorkbookSheetDescriptor` |
| 传旧模型的浏览器打印 | [Node 输出](rendering.md) | 打印实现保留在包内，公开入口接受存储。浏览器端可由宿主请求输出 |
| `forceAssemble`、`streamThresholdBytes` 等导入导出开关 | 删除这些字段 | Office 的选项、结果和报告由公开声明定义 |
| 编辑器模块直接构造内部组件、调用 DOM 辅助 | [挂载控制器](workbench.md) | 编辑器根入口仅导出三种控制器及三个挂载函数的运行时值。类型用 `import type`，React 组件仍从 `@doffi/editor/react` 导入 |
| 旧页面参数、私有事件与 CSS | `?word=1`、`?workbook=1`、`?presentation=1` | 宿主通过公开命令、回调和状态接入。不要依赖画布内部选择器 |

`@doffi/core/workbook-worker` 子路径不变。存量显式清单的文档 ID、快照、剪贴板、模板和样式键均无需迁移；仅 `InMemoryWorkbookChunkStore()` 无参构造的默认内存测试 ID 由 `"workbook-v3"` 改为 `"workbook"`，实际宿主应始终显式传入自己的 `documentId`。`@doffi/render/internal` 已删除，`@doffi/core/internal` 仅供[包依赖白名单](architecture.md)使用。下表中“内部”表示取消外部导入，名称只供仓库维护者追踪。

内部 `openDocument` 仅支持 Word 和 PPT。旧版 v1 工作簿清单通过结构校验后返回 `UnsupportedFormat`，清单损坏仍返回 `InvalidDocument`。工作簿请通过 XLSX 导入或列式会话打开。同步和异步的 `writeDocumentZip`、`writeDocumentZipAsync` 默认执行相同的文档校验。读取 ZIP 仅负责解包和检查容器限制。

`OpenDocumentOptions.kind` 和继承该字段的 `DocumentZipOptions.kind` 仅接受 `"document"` 或 `"presentation"`。删除这些选项中的 `workbookLimits`。原生 XLSX 导入仍支持 `workbookLimits`，原生 ZIP 写入仍可指定 `container: "opc"`。DWT2、DWV2 和协作日志格式保持不变。

## 逐项变更

表格按原入口排序，覆盖撤下、同名语义变化和改名的导出。未列出的名称保留，调用签名变化以上表为准。`@doffi/office`、`@doffi/node` 的根入口名称未变。

### @doffi/core

| 原名称 | 原导出 | 迁移目标 |
| --- | --- | --- |
| `ContentDocumentModel` | 类型 | 内部使用 |
| `ContentDocumentSnapshot` | 类型 | 内部使用 |
| `ContentTreeInput` | 类型 | 内部使用 |
| `ContentTreeNode` | 类型 | 内部使用 |
| `ContentTreeVisitor` | 类型 | 内部使用 |
| `DocumentModel` | 类型 | 已删除 |
| `DocumentSnapshot` | 类型 | 已删除 |
| `PresentationChunkPlan` | 类型 | 内部使用 |
| `PresentationV3ObjectInput` | 类型 | `PresentationObjectInput`（仅类型） |
| `WORD_V3_OBJECT` | 值 | `WORD_OBJECT`（运行时值） |
| `WORD_V3_SEPARATOR` | 值 | `WORD_SEPARATOR`（运行时值） |
| `WORKBOOK_V3_ICON_SETS` | 值 | `WORKBOOK_ICON_SETS`（运行时值） |
| `WordChunkPlan` | 类型 | 内部使用 |
| `WordLocalRecords` | 类型 | 内部使用 |
| `WordStreamValidation` | 类型 | 内部使用 |
| `WordValidationIndex` | 类型 | 内部使用 |
| `WorkbookCell` | 类型 | 原 HTML 单元格收回。新同名类型只表示列式单元格 |
| `WorkbookChartSource` | 类型 | 内部使用 |
| `WorkbookFilterState` | 值 | 旧构造器收回为内部 WorkbookFilterEngine。新同名类型只描述状态 |
| `WorkbookFormulaBridge` | 值 | 已删除 |
| `WorkbookModel` | 类型 | 旧模型已删除。宿主使用 WorkbookPackageStore |
| `WorkbookSnapshot` | 类型 | 旧快照已删除。通过工作簿会话读取数据 |
| `WorkbookV3Asset` | 类型 | `WorkbookAssetReference`（仅类型） |
| `WorkbookV3AxisSize` | 类型 | `WorkbookAxisSize`（仅类型） |
| `WorkbookV3Cell` | 类型 | `WorkbookCell`（仅类型） |
| `WorkbookV3CommentEdit` | 类型 | `WorkbookCommentEdit`（仅类型） |
| `WorkbookV3CommentThread` | 类型 | `WorkbookCommentThread`（仅类型） |
| `WorkbookV3DataBarParameters` | 类型 | `WorkbookDataBarParameters`（仅类型） |
| `WorkbookV3FillOptions` | 类型 | `WorkbookFillOptions`（仅类型） |
| `WorkbookV3Filter` | 类型 | `WorkbookFilter`（仅类型） |
| `WorkbookV3FilterRecord` | 类型 | `WorkbookFilterRecord`（仅类型） |
| `WorkbookV3FilterState` | 类型 | `WorkbookFilterState`（仅类型） |
| `WorkbookV3FormatOptions` | 类型 | `WorkbookFormatOptions`（仅类型） |
| `WorkbookV3IconReference` | 类型 | `WorkbookIconReference`（仅类型） |
| `WorkbookV3IconSetName` | 类型 | `WorkbookIconSetName`（仅类型） |
| `WorkbookV3NativeVisualRule` | 类型 | `WorkbookNativeVisualRule`（仅类型） |
| `WorkbookV3PackageStore` | 类型 | `WorkbookPackageStore`（仅类型） |
| `WorkbookV3Plan` | 类型 | 删除，无需替换 |
| `WorkbookV3Range` | 类型 | `WorkbookSheetRange`（仅类型） |
| `WorkbookV3ResolvedVisualRule` | 类型 | `WorkbookResolvedVisualRule`（仅类型） |
| `WorkbookV3RichTextCell` | 类型 | `WorkbookRichTextCell`（仅类型） |
| `WorkbookV3SharedData` | 类型 | `WorkbookSharedData`（仅类型） |
| `WorkbookV3Sheet` | 类型 | `WorkbookSheetDescriptor`（仅类型） |
| `WorkbookV3StyleGroup` | 类型 | `WorkbookStyleGroup`（仅类型） |
| `WorkbookV3VisualRuleBase` | 类型 | `WorkbookVisualRuleBase`（仅类型） |
| `WorkbookV3VisualRuleReadResponse` | 类型 | `WorkbookVisualRuleReadResponse`（仅类型） |
| `WorkbookV3VisualRuleReader` | 类型 | `WorkbookVisualRuleReader`（仅类型） |
| `WorkbookV3VisualRules` | 值 | 内部 WorkbookVisualRuleEngine |
| `WorkbookV3VisualThreshold` | 类型 | `WorkbookVisualThreshold`（仅类型） |
| `WorkbookWindow` | 类型 | 旧窗口已删除。通过工作簿会话读取窗口 |
| `assemblePresentationPackage` | 值 | 内部使用 |
| `assembleWordPackage` | 值 | 内部使用 |
| `bodyTags` | 值 | 内部使用 |
| `byteSize` | 值 | 内部使用 |
| `captureContentModel` | 值 | 内部使用 |
| `captureWorkbookModel` | 值 | 已删除 |
| `collectWorkbookFilteredRows` | 值 | 内部使用 |
| `createPresentationChunkPlan` | 值 | 内部使用 |
| `createTreeAssetDescriptor` | 值 | 内部使用 |
| `createV3FilterState` | 值 | `createWorkbookFilterState`（运行时值） |
| `createWordChunkPlan` | 值 | 内部使用 |
| `createWordChunkStream` | 值 | 内部使用 |
| `createWorkbookCachedEvaluator` | 值 | 内部使用 |
| `createWorkbookCalculatedEvaluator` | 值 | 内部使用 |
| `createWorkbookCalculator` | 值 | 内部使用 |
| `createWorkbookChartSource` | 值 | 内部使用 |
| `createWorkbookScalarEvaluator` | 值 | 内部使用 |
| `createWorkbookTableFormatResolver` | 值 | 内部使用 |
| `isWorkbookV3ErrorValue` | 值 | `isWorkbookErrorValue`（运行时值） |
| `iterateWorkbookRows` | 值 | 内部使用 |
| `normalizeJsonSizes` | 值 | 内部使用 |
| `openContentModelFromCas` | 值 | 内部使用 |
| `openContentModelFromTree` | 值 | 内部使用 |
| `openDocument` | 值 | 内部使用 |
| `prepareWorkbookV3Fill` | 值 | `prepareWorkbookFill`（运行时值） |
| `projectWorkbookV3Preview` | 值 | 已删除 |
| `readLimits` | 值 | 内部使用 |
| `readWorkbookChangeImpact` | 值 | 已删除 |
| `readWorkbookRowVisibility` | 值 | 内部使用 |
| `readWorkbookRules` | 值 | 内部使用 |
| `readWorkbookV3Styles` | 值 | `readWorkbookStyles`（运行时值） |
| `resolveReference` | 值 | 内部使用 |
| `resolveWorkbookCellFormat` | 值 | 内部使用 |
| `structuralTags` | 值 | 内部使用 |
| `validateAnnotations` | 值 | 内部使用 |
| `validateHtmlAttribute` | 值 | 内部使用 |
| `validateManifest` | 值 | 内部使用 |
| `validateV3FilterState` | 值 | `validateWorkbookFilterState`（运行时值） |
| `validateWord` | 值 | 内部使用 |
| `validateWorkbookV3AssetFormat` | 值 | 使用 validateAssetFormat |
| `validateWorkbookV3VisualRule` | 值 | `validateWorkbookVisualRule`（运行时值） |
| `walkContentDocumentTree` | 值 | 内部使用 |
| `workbookV3IconCount` | 值 | `workbookIconCount`（运行时值） |
| `workbookV3SheetMetadata` | 值 | `workbookSheetMetadata`（运行时值） |
| `workbookV3ShiftIndex` | 值 | `workbookShiftIndex`（运行时值） |
| `workbookV3StyleKey` | 值 | `workbookStyleKey`（运行时值） |

### @doffi/render 与 @doffi/render/contracts

托管 Chromium 工作簿打印改用 `BrowserRenderBridge.mountWorkbook(input, options)`。两个入口都导出 `BrowserWorkbookPackage`，结构与 `BrowserWordPackage` 相同。仅传输工作簿显示资源，打印设置和 `format`、`pageIndex`、`scale`、`maxPixels` 一次传入。桥接实现必须提供 `mountWorkbook`。旧 `mount`、`paintWorkbookVisuals` 和 `BrowserWorkbookVisualPayload` 已删除。应用仍调用 Node 的 `renderToPdfPng`。默认按当前值打印。传入 `{ workbook: { formulaValues: "cached" } }` 时，加载分块不会触发隐式重算。检查报告的 `formulaCells` 区分有效、导入、过期和缺失的缓存。

以下前三个 `Browser*` 类型同时在 `@doffi/render` 和 `@doffi/render/contracts` 导出；此外 `WordRenderReport`、`BrowserRenderBridge` 与输出报告页 ID 也有如下成员改名：

| 公开成员或报告字段 | 旧名称 / 格式 | 迁移目标 |
| --- | --- | --- |
| `WordRenderReport` 字段 | `v3PageBoundaries` | `pageBoundaries` |
| `BrowserRenderBridge` 方法 | `mountWordV3`、`mountPresentationV3`、`paintWorkbookV3Visuals` | `mountWord`、`mountPresentation`。工作簿改用 `mountWorkbook` |
| 输出报告页面 ID | `word-v3-${index}`、`presentation-v3-${index}` | `doffi-word-${index}`、`doffi-presentation-${index}` |

| 原名称 | 原导出 | 迁移目标 |
| --- | --- | --- |
| `BrowserPresentationV3Package` | 类型 | `BrowserPresentationPackage`（仅类型） |
| `BrowserWordV3Package` | 类型 | `BrowserWordPackage`（仅类型） |
| `BrowserWorkbookV3VisualPayload` | 类型 | 已删除 |
| `PresentationV3ChartThumbnailPlan` | 类型 | `PresentationChartThumbnailPlan`（仅类型） |
| `PresentationV3PrintDocument` | 类型 | `PresentationPrintDocument`（仅类型） |
| `PresentationV3PrintOptions` | 类型 | `PresentationPrintOptions`（仅类型） |
| `PresentationV3Scene` | 类型 | `PresentationScene`（仅类型） |
| `PresentationV3SceneBuilder` | 值 | `PresentationSceneBuilder`（运行时值） |
| `PresentationV3SceneObject` | 类型 | `PresentationSceneObject`（仅类型） |
| `PresentationV3Stage` | 值 | `PresentationStage`（运行时值） |
| `PresentationV3StageOptions` | 类型 | `PresentationStageOptions`（仅类型） |
| `PresentationV3TextMetrics` | 类型 | `PresentationTextMetrics`（仅类型） |
| `WordV3FieldContext` | 类型 | `WordFieldContext`（仅类型） |
| `WordV3PageBoundary` | 类型 | `WordPageBoundary`（仅类型） |
| `WordV3PrintDocument` | 类型 | `WordPrintDocument`（仅类型） |
| `WordV3PrintOptions` | 类型 | `WordPrintOptions`（仅类型） |
| `WorkbookPrintDocument` | 类型 | 内部使用 |
| `WorkbookPrintOptions` | 类型 | 内部使用 |
| `WorkbookV3VisualRule` | 类型 | `WorkbookCanvasVisualRule`（仅类型） |
| `buildWordV3CitationOrder` | 值 | `buildWordCitationOrder`（运行时值） |
| `composeWordV3ChunkFields` | 值 | `composeWordChunkFields`（运行时值） |
| `createWordV3ChunkLayer` | 值 | `createWordChunkLayer`（运行时值） |
| `evaluateWordV3FieldInstruction` | 值 | `evaluateWordFieldInstruction`（运行时值） |
| `growPresentationV3TextBox` | 值 | `growPresentationTextBox`（运行时值） |
| `isPresentationV3GeneratedNode` | 值 | `isPresentationGeneratedNode`（运行时值） |
| `mountPresentationV3Stage` | 值 | `mountPresentationStage`（运行时值） |
| `nextPresentationV3FontScale` | 值 | `nextPresentationFontScale`（运行时值） |
| `paintPresentationV3Thumbnail` | 值 | `paintPresentationThumbnail`（运行时值） |
| `planPresentationV3ChartThumbnail` | 值 | `planPresentationChartThumbnail`（运行时值） |
| `presentationV3FieldSourceText` | 值 | `presentationFieldSourceText`（运行时值） |
| `presentationV3Geometry` | 值 | `presentationGeometry`（运行时值） |
| `presentationV3Text` | 值 | `presentationText`（运行时值） |
| `readWordV3PageBoundary` | 值 | `readWordPageBoundary`（运行时值） |
| `renderPresentationV3Print` | 值 | `renderPresentationPrint`（运行时值） |
| `renderPresentationV3TextContent` | 值 | `renderPresentationTextContent`（运行时值） |
| `renderWordV3Print` | 值 | `renderWordPrint`（运行时值） |
| `renderWorkbookPrint` | 值 | 改用 @doffi/node 的 renderToPdfPng |
| `wordV3NodePage` | 值 | `wordNodePage`（运行时值） |
| `wordV3PageLabel` | 值 | `wordPageLabel`（运行时值） |

### @doffi/editor

| 原名称 | 原导出 | 迁移目标 |
| --- | --- | --- |
| `FloatingWorkbookEditor` | 值 | `FloatingWorkbookEditor`（仅类型） |
| `PresentationV3ChromeOptions` | 类型 | `PresentationChromeOptions`（仅类型） |
| `PresentationV3Editor` | 值 | `PresentationEditorController`（运行时值） |
| `PresentationV3EditorOptions` | 类型 | `PresentationEditorOptions`（仅类型） |
| `PresentationV3EditorState` | 类型 | `PresentationEditorState`（仅类型） |
| `PresentationV3ObjectClipboard` | 值 | 收回，使用编辑器或工作台命令 |
| `PresentationV3ObjectStylePatch` | 类型 | `PresentationObjectStylePatch`（仅类型） |
| `PresentationV3ObjectSummary` | 类型 | `PresentationObjectSummary`（仅类型） |
| `PresentationV3TableCellRef` | 类型 | `PresentationTableCellRef`（仅类型） |
| `PresentationV3TextFormatState` | 类型 | `PresentationTextFormatState`（仅类型） |
| `PresentationV3TextFormatValues` | 类型 | `PresentationTextFormatValues`（仅类型） |
| `PresentationV3TextInput` | 值 | 收回，使用编辑器或工作台命令 |
| `WORD_V3_AUTOTEXT_KEY` | 值 | 收回，使用编辑器或工作台命令 |
| `WORD_V3_DEFAULT_TEMPLATE_KEY` | 值 | 收回，使用编辑器或工作台命令 |
| `WordV3Annotations` | 值 | `WordAnnotations`（仅类型） |
| `WordV3AutoTextEntry` | 类型 | `WordAutoTextEntry`（仅类型） |
| `WordV3ChromeOptions` | 类型 | `WordChromeOptions`（仅类型） |
| `WordV3Collaboration` | 值 | 收回，使用编辑器或工作台命令 |
| `WordV3Commands` | 值 | `WordCommands`（仅类型） |
| `WordV3DefaultTemplate` | 类型 | `WordDefaultTemplate`（仅类型） |
| `WordV3Editor` | 值 | `WordEditorController`（运行时值） |
| `WordV3EditorMode` | 类型 | `WordEditorMode`（仅类型） |
| `WordV3EditorOptions` | 类型 | `WordEditorOptions`（仅类型） |
| `WordV3EditorState` | 类型 | `WordEditorState`（仅类型） |
| `WordV3Fields` | 值 | `WordFields`（仅类型） |
| `WordV3Find` | 值 | 改用控制器 find、replaceMatch 和 replaceAll |
| `WordV3FindMatch` | 类型 | `WordFindMatch`（仅类型） |
| `WordV3FindOptions` | 类型 | `WordFindOptions`（仅类型） |
| `WordV3FindResult` | 类型 | `WordFindResult`（仅类型） |
| `WordV3Input` | 值 | 收回，使用编辑器或工作台命令 |
| `WordV3LivePreview` | 值 | 收回，使用编辑器或工作台命令 |
| `WordV3NumberingOption` | 类型 | `WordNumberingOption`（仅类型） |
| `WordV3OutlineItem` | 类型 | `WordOutlineItem`（仅类型） |
| `WordV3PasteData` | 类型 | `WordPasteData`（仅类型） |
| `WordV3Pins` | 值 | 收回，使用编辑器或工作台命令 |
| `WordV3Point` | 类型 | `WordPoint`（仅类型） |
| `WordV3Range` | 类型 | `WordRange`（仅类型） |
| `WordV3Resize` | 类型 | `WordResize`（仅类型） |
| `WordV3Review` | 值 | `WordReview`（仅类型） |
| `WordV3Selection` | 值 | `WordSelection`（仅类型） |
| `WordV3SelectionFormat` | 类型 | `WordSelectionFormat`（仅类型） |
| `WordV3TableCellContext` | 类型 | `WordTableCellContext`（仅类型） |
| `WordV3TableResize` | 值 | 收回，使用编辑器或工作台命令 |
| `WordV3TemplateStorage` | 类型 | `WordTemplateStorage`（仅类型） |
| `WordV3TextPart` | 类型 | `WordTextPart`（仅类型） |
| `WordV3TocEntry` | 类型 | 从 `@doffi/core` 导入 `WordTocEntry` |
| `WordV3TocField` | 类型 | 从 `@doffi/core` 导入 `WordTocField` |
| `WordV3TocNodeChange` | 类型 | 从 `@doffi/core` 导入 `WordTocNodeChange` |
| `WordV3TocPlan` | 类型 | 从 `@doffi/core` 导入 `WordTocPlan` |
| `WorkbookV3ActiveCellSnapshot` | 类型 | `WorkbookActiveCellSnapshot`（仅类型） |
| `WorkbookV3CellEdit` | 类型 | `WorkbookCellEdit`（仅类型） |
| `WorkbookV3ChromeOptions` | 类型 | `WorkbookChromeOptions`（仅类型） |
| `WorkbookV3ClipboardSnapshot` | 类型 | `WorkbookClipboardSnapshot`（仅类型） |
| `WorkbookV3Editor` | 值 | `WorkbookEditorController`（运行时值） |
| `WorkbookV3EditorOptions` | 类型 | `WorkbookEditorOptions`（仅类型） |
| `WorkbookV3EditorState` | 类型 | `WorkbookEditorState`（仅类型） |
| `WorkbookV3FindMatch` | 类型 | `WorkbookFindMatch`（仅类型） |
| `WorkbookV3FindOptions` | 类型 | `WorkbookFindOptions`（仅类型） |
| `WorkbookV3SelectionFormat` | 类型 | `WorkbookSelectionFormat`（仅类型） |
| `WorkbookV3SelectionSummary` | 类型 | `WorkbookSelectionSummary`（仅类型） |
| `WorkbookV3UISession` | 类型 | `WorkbookUISession`（仅类型） |
| `encodeWorkbookTSVCell` | 值 | 收回，使用编辑器或工作台命令 |
| `loadWordV3AutoText` | 值 | 收回，使用编辑器或工作台命令 |
| `loadWordV3DefaultTemplate` | 值 | WordEditorController.loadDefaultTemplate |
| `mountPresentationV3Editor` | 值 | `mountPresentationEditor`（运行时值） |
| `mountWordV3Editor` | 值 | `mountWordEditor`（运行时值） |
| `mountWorkbookV3Editor` | 值 | `mountWorkbookEditor`（运行时值） |
| `parseWordV3Clipboard` | 值 | 收回，使用编辑器或工作台命令 |
| `parseWorkbookTSV` | 值 | 收回，使用编辑器或工作台命令 |
| `planWordV3TocRefresh` | 值 | 从 `@doffi/core` 导入 `planWordTocRefresh` |
| `readWorkbookV3SelectionFormat` | 值 | 收回，使用编辑器或工作台命令 |
| `resetWordV3AutoText` | 值 | 收回，使用编辑器或工作台命令 |
| `resetWordV3DefaultTemplate` | 值 | 收回，使用编辑器或工作台命令 |
| `saveWordV3AutoText` | 值 | 收回，使用编辑器或工作台命令 |
| `saveWordV3DefaultTemplate` | 值 | 收回，使用编辑器或工作台命令 |
| `wordV3AutoTextBuildingBlock` | 值 | 收回，使用编辑器或工作台命令 |
| `wordV3ClipboardContent` | 值 | 收回，使用编辑器或工作台命令 |
| `wordV3ClipboardHtml` | 值 | 收回，使用编辑器或工作台命令 |
| `wordV3DomBoundary` | 值 | 收回，使用编辑器或工作台命令 |
| `wordV3DomPoint` | 值 | 收回，使用编辑器或工作台命令 |

### @doffi/editor/react

| 原名称 | 原导出 | 迁移目标 |
| --- | --- | --- |
| `PresentationV3WorkbenchInstance` | 类型 | `PresentationWorkbenchInstance`（仅类型） |
| `WordV3SessionPrintOptions` | 类型 | `WordSessionPrintOptions`（仅类型） |
| `WordV3WorkbenchInstance` | 类型 | `WordWorkbenchInstance`（仅类型） |
| `WorkbookV3WorkbenchInstance` | 类型 | `WorkbookWorkbenchInstance`（仅类型） |
| `printWordV3Session` | 值 | `printWordSession`（运行时值） |
