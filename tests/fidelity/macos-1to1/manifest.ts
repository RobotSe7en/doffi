/** Microsoft Office macOS 1:1 observations and directly associated V1 regressions.
 * V1 is provenance, never a runtime dependency or an Office image oracle. */
export const macosParityBaseline = "a0573aacf72074ed021a24d457335e855fabadb9";
export const macosParityCases = [
  {
    "id": "MAC-WORD-01",
    "oldPath": "tests/browser/word-parity-1to1.spec.ts",
    "oldCase": "1:1 Word parity rendering",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 1,
    "newCase": "MAC-WORD-01"
  },
  {
    "id": "MAC-WORD-02",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "Wave 2 rendering",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 1,
    "newCase": "MAC-WORD-02"
  },
  {
    "id": "MAC-WORD-03",
    "oldPath": "tests/browser/word-table-indent-cases.ts",
    "oldCase": "native table indentation resolves compatibility, inherited styles and leading-cell overrides",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 8,
    "newCase": "MAC-WORD-03"
  },
  {
    "id": "MAC-WORD-04",
    "oldPath": "tests/browser/word-table-default-cases.ts",
    "oldCase": "native stock table defaults differ from custom and absent styles",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 20,
    "newCase": "MAC-WORD-04"
  },
  {
    "id": "MAC-WORD-05",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "Word exact row heights add the largest bottom margin and minimum heights reserve margins and collapsed borders",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 4,
    "newCase": "MAC-WORD-05"
  },
  {
    "id": "MAC-WORD-06",
    "oldPath": "tests/browser/word-row-exception-scope-cases.ts",
    "oldCase": "Word row exception scopes retain one grid",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 34,
    "newCase": "MAC-WORD-06"
  },
  {
    "id": "MAC-WORD-07",
    "oldPath": "tests/browser/word-floating-compatibility-cases.ts",
    "oldCase": "native floating cell scope and physical table origin",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 12,
    "newCase": "MAC-WORD-07"
  },
  {
    "id": "MAC-WORD-08",
    "oldPath": "tests/browser/word-floating-compatibility-cases.ts",
    "oldCase": "native shape text margins retain their defaults and explicit zero",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 2,
    "newCase": "MAC-WORD-08"
  },
  {
    "id": "MAC-WORD-09",
    "oldPath": "tests/browser/word-floating-compatibility-cases.ts",
    "oldCase": "producer floating text stays editable with script fonts, scale, locks, hidden objects and table story isolation",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 5,
    "newCase": "MAC-WORD-09"
  },
  {
    "id": "MAC-WORD-10",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "omitted native single spacing matches explicit automatic spacing in table text and floating text",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 1,
    "newCase": "MAC-WORD-10"
  },
  {
    "id": "MAC-WORD-11",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "centered wrapping composes with paragraph alignment and character grids; long unspaced Latin; multi-float wrap",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 6,
    "newCase": "MAC-WORD-11"
  },
  {
    "id": "MAC-WORD-12",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "floating text inherits its physical section line grid while exact spacing and snap-off stay independent",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 1,
    "newCase": "MAC-WORD-12"
  },
  {
    "id": "MAC-WORD-13",
    "oldPath": "tests/browser/word-gap-closure.spec.ts",
    "oldCase": "WORD-03 renders double-strike+underline, hidden text, position, emphasis, character border, words-underline, and OpenType",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 1,
    "newCase": "MAC-WORD-13"
  },
  {
    "id": "MAC-WORD-14",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "INDEX/TOA source geometry extended to two current measured pages",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 4,
    "newCase": "MAC-WORD-14"
  },
  {
    "id": "MAC-WORD-15",
    "oldPath": "packages/render/tests/word-fields-wave2.test.ts",
    "oldCase": "Word field switches format numbers, Chinese numerals, Roman numerals, case and ordinal text",
    "newPath": "tests/fidelity/macos-1to1/macos-word-fields.test.ts",
    "variants": 1,
    "newCase": "MAC-WORD-15"
  },
  {
    "id": "MAC-WORD-16",
    "oldPath": "packages/render/tests/word-fields-wave2.test.ts",
    "oldCase": "IF, COMPARE and SYMBOL fields evaluate Word conditions, wildcards and codepoints",
    "newPath": "tests/fidelity/macos-1to1/macos-word-fields.test.ts",
    "variants": 1,
    "newCase": "MAC-WORD-16"
  },
  {
    "id": "MAC-WORD-17",
    "oldPath": "packages/render/tests/word-fields-wave2.test.ts",
    "oldCase": "XE/INDEX parses multi-level entries, compresses page ranges and emits alpha headings",
    "newPath": "tests/fidelity/macos-1to1/macos-word-fields.test.ts",
    "variants": 1,
    "newCase": "MAC-WORD-17"
  },
  {
    "id": "MAC-WORD-18",
    "oldPath": "packages/render/tests/word-fields-wave2.test.ts",
    "oldCase": "TA/TOA groups legal authorities by category and collapses 5+ pages into passim",
    "newPath": "tests/fidelity/macos-1to1/macos-word-fields.test.ts",
    "variants": 1,
    "newCase": "MAC-WORD-18"
  },
  {
    "id": "MAC-WORD-19",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "native automatic row height follows a CJK face for Latin too, with proportional metrics across sizes and clean input undo",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 2,
    "newCase": "MAC-WORD-19"
  },
  {
    "id": "MAC-WORD-20",
    "oldPath": "tests/browser/word-table-indent-cases.ts",
    "oldCase": "physical CSS table margins survive legacy DOCX export and input undo without acquiring a second inset",
    "newPath": "tests/fidelity/macos-1to1/macos-word-layout.test.ts",
    "variants": 1,
    "newCase": "MAC-WORD-20"
  },
  {
    "id": "MAC-UI-01",
    "oldPath": "tests/browser/word-parity-1to1.spec.ts + tests/browser/word-gap-closure.spec.ts",
    "oldCase": "Word UI fixes, dialogs, contextual header/footer & table tabs, protection, outline, gridlines, immersive reader, split window and 400% zoom; UI-01 and WORD-02 single/multiple/page-width zoom modes are mutually exclusive, and draft/focus views work cleanly",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS parity: gridlines, outline, immersive reading, split and page-fit stay on current source and reach 400%",
    "variants": 1
  },
  {
    "id": "MAC-UI-02",
    "oldPath": "tests/browser/word-gap-closure.spec.ts + tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "UI-02 Selection Pane rename/hide/show/reorder, contextual Table tabs, context menu, sort, and text<->table work end-to-end; Wave 2 editing workflows: grouped font menu, reversible live hover preview, Paste Special, Cover Page, Quick Parts, WordArt, Academic dialogs, Templates, Tabbed dialogs, Draw Table and Alt Key Tips",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS UI-02/wave 2: sort, text/table conversion, table property tabs, context commands and draw-table mode use current source",
    "variants": 1
  },
  {
    "id": "MAC-UI-03",
    "oldPath": "tests/browser/word-parity-1to1.spec.ts + tests/browser/word-gap-closure.spec.ts",
    "oldCase": "Word UI fixes, dialogs, contextual header/footer & table tabs, protection, outline, gridlines, immersive reader, split window and 400% zoom; Word paste modes menu, Insert blank page & date/time field, and Review comment prev/next/resolve/delete work end-to-end",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS parity: dedicated page borders, symbols, track changes and reversible protection use current Kernel commands",
    "variants": 1
  },
  {
    "id": "MAC-UI-04",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "Wave 2 editing workflows: grouped font menu, reversible live hover preview, Paste Special, Cover Page, Quick Parts, WordArt, Academic dialogs, Templates, Tabbed dialogs, Draw Table and Alt Key Tips",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS parity: academic sources and template dialogs persist through the current source without old Session access",
    "variants": 1
  },
  {
    "id": "MAC-UI-05",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "Wave 2 editing workflows: grouped font menu, reversible live hover preview, Paste Special, Cover Page, Quick Parts, WordArt, Academic dialogs, Templates, Tabbed dialogs, Draw Table and Alt Key Tips",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS wave 2: cover insert/remove/undo, Quick Parts, WordArt and enabled style sets use current typed transactions",
    "variants": 1
  },
  {
    "id": "MAC-UI-06",
    "oldPath": "tests/browser/word-parity-1to1.spec.ts",
    "oldCase": "Word UI fixes, dialogs, contextual header/footer & table tabs, protection, outline, gridlines, immersive reader, split window and 400% zoom",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS parity: header editing and double-click context stay in the current page and return to the body",
    "variants": 1
  },
  {
    "id": "MAC-UI-07",
    "oldPath": "tests/browser/word-gap-closure.spec.ts",
    "oldCase": "UI-02 Selection Pane rename/hide/show/reorder, contextual Table tabs, context menu, sort, and text<->table work end-to-end",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS UI-02: selection pane renames, hides, reveals and reorders live Kernel drawing objects",
    "variants": 1
  },
  {
    "id": "MAC-UI-08",
    "oldPath": "tests/browser/pagination.spec.ts + tests/browser/word-floating-compatibility-cases.ts",
    "oldCase": "Single-click object selection, drag/resize and double-click floating text editing (2026-11-26 native Office record)",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS floating-text parity: pointer movement/resize commits once, cancel preserves source, and text-story input never moves the object",
    "variants": 1
  },
  {
    "id": "MAC-UI-09",
    "oldPath": "tests/browser/word-gap-closure.spec.ts",
    "oldCase": "Word paste modes menu, Insert blank page & date/time field, and Review comment prev/next/resolve/delete work end-to-end",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS review tools: paste choices, automatic date field, blank page and comment navigation/resolve/delete use current transactions",
    "variants": 1
  },
  {
    "id": "MAC-UI-10",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "Wave 2 editing workflows: grouped font menu, reversible live hover preview, Paste Special, Cover Page, Quick Parts, WordArt, Academic dialogs, Templates, Tabbed dialogs, Draw Table and Alt Key Tips; Word Ribbon 1:1 galleries, docked side panes, table grid, shapes, layout menus, and contextual tabs",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS Ribbon/wave 2: font hover is reversible, panes stay docked, table grid and layout controls preserve the original user assertions",
    "variants": 1
  },
  {
    "id": "MAC-UI-11",
    "oldPath": "tests/browser/word-gap-closure.spec.ts",
    "oldCase": "WORD-03 Font dialog, hidden marks toggle, character border, changeCase, and dynamic theme palette work end-to-end",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS WORD-03: font dialog, hidden marks, character border, case changes and live theme palette use current input and undo",
    "variants": 1
  },
  {
    "id": "MAC-PPT-NUM",
    "oldPath": "packages/office/tests/pptx-import.test.ts",
    "oldCase": "preserves native firstSlideNum and rejects invalid numbers",
    "newPath": "tests/fidelity/macos-1to1/macos-pptx-parity.test.ts",
    "newCase": "MAC-PPT-NUM",
    "variants": 6
  },
  {
    "id": "MAC-PPT-FONT",
    "oldPath": "packages/office/tests/pptx-import.test.ts",
    "oldCase": "retains an out-of-order east-Asian font as inactive",
    "newPath": "tests/fidelity/macos-1to1/macos-pptx-parity.test.ts",
    "newCase": "MAC-PPT-FONT",
    "variants": 1
  },
  {
    "id": "MAC-PPT-CSS",
    "oldPath": "packages/office/tests/pptx-import.test.ts",
    "oldCase": "imports 6000 repeated native runs through editing and native reopening",
    "newPath": "tests/fidelity/macos-1to1/macos-pptx-parity.test.ts",
    "newCase": "MAC-PPT-CSS",
    "variants": 1
  },
  {
    "id": "MAC-PPT-STRUT",
    "oldPath": "tests/browser/presentation.spec.ts",
    "oldCase": "small DrawingML runs set paragraph line boxes through preview, editing, undo and print",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "newCase": "MAC-PPT-STRUT",
    "variants": 1
  },
  {
    "id": "MAC-PPT-FIELD",
    "oldPath": "tests/browser/presentation.spec.ts",
    "oldCase": "slide fields and printed page labels respect firstSlideNum without rewriting caches",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "newCase": "MAC-PPT-FIELD",
    "variants": 2
  },
  {
    "id": "MAC-PPT-TINY",
    "oldPath": "tests/browser/presentation.spec.ts",
    "oldCase": "tiny group coordinates remain visible; conditioned pointer movement and resize retain source units",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "newCase": "MAC-PPT-TINY",
    "variants": 1
  },
  {
    "id": "MAC-PPT-BULLET",
    "oldPath": "tests/browser/presentation.spec.ts",
    "oldCase": "custom square bullets retain authored color and native glyph fallback",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "newCase": "MAC-PPT-BULLET",
    "variants": 1
  },
  {
    "id": "MAC-FONT-LATE",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "delayed hosted fonts preserve composition, selection and subsequent input",
    "newPath": "tests/fidelity/macos-1to1/macos-font-parity.test.ts",
    "newCase": "MAC-FONT-LATE",
    "variants": 1
  },
  {
    "id": "MAC-WORD-DRAFT",
    "oldPath": "tests/browser/word-gap-closure.spec.ts",
    "oldCase": "draft uses continuous viewport-width layout while physical print remains unchanged",
    "newPath": "tests/fidelity/macos-1to1/macos-word-draft.test.ts",
    "newCase": "MAC-WORD-DRAFT",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-01",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts + packages/office/tests/docx-word-wave2-parity.test.ts",
    "oldCase": "Native semantic counterpart of keeps native page, section, bibliography, template and protection settings in reversible Kernel records",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-OPTIONS keeps native page, section, bibliography, template and protection settings in reversible Kernel records",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-02",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "Native semantic counterpart of preserves UTF-16 source text and reversible ruby origins across existing formatting",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-RUBY preserves UTF-16 source text and reversible ruby origins across existing formatting",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-03",
    "oldPath": "tests/browser/word-parity-1to1.spec.ts",
    "oldCase": "Native semantic counterpart of inserts editable header/footer stories atomically and preserves them across package reopen",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-STORY inserts editable header/footer stories atomically and preserves them across package reopen",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-04",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts + tests/browser/word-parity-1to1.spec.ts",
    "oldCase": "Native semantic counterpart of creates reversible native insert/delete/format records and enforces document protection",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-TRACK creates reversible native insert/delete/format records and enforces document protection",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-05",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "Native semantic counterpart of creates bounded CJK/word native revisions through the current Kernel in one history step",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-COMPARE creates bounded CJK/word native revisions through the current Kernel in one history step",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-06",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts + packages/office/tests/docx-word-gap-closure.test.ts",
    "oldCase": "Native semantic counterpart of sorts, distributes, splits and converts current table structures with exact Undo",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-TABLE sorts, distributes, splits and converts current table structures with exact Undo",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-07",
    "oldPath": "packages/office/tests/docx-word-gap-closure.test.ts",
    "oldCase": "Native semantic counterpart of inserts editable source objects and updates appearance, visibility, names and layers atomically",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-DRAWING inserts editable source objects and updates appearance, visibility, names and layers atomically",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-08",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "Native semantic counterpart of preserves six native-themed cover presets, editable Quick Parts and an atomic style set",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-COVER preserves six native-themed cover presets, editable Quick Parts and an atomic style set",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-09",
    "oldPath": "tests/browser/word-gap-closure.spec.ts + packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "Native semantic counterpart of inserts two real page breaks as one history step and respects comment-only protection",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-BLANK inserts two real page breaks as one history step and respects comment-only protection",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-10",
    "oldPath": "packages/office/tests/docx-word-gap-closure.test.ts",
    "oldCase": "Native semantic counterpart of preserves distinct appearances and removes multiple objects in a single undo step",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-DRAWING-BATCH preserves distinct appearances and removes multiple objects in a single undo step",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-11",
    "oldPath": "packages/office/tests/docx-word-gap-closure.test.ts",
    "oldCase": "Native semantic counterpart of transfers native objects and permanent text anchors through sort and both table conversions",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-CSV transfers native objects and permanent text anchors through sort and both table conversions",
    "variants": 1
  },
  {
    "id": "MAC-CORE-GUARD-12",
    "oldPath": "packages/office/tests/docx-word-wave2-parity.test.ts + packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "Native semantic counterpart of batches native mark-all and document options atomically, with zero partial changes on invalid input",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-parity.test.ts",
    "newCase": "MAC-WORD-FIELDS batches native mark-all and document options atomically, with zero partial changes on invalid input",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-GUARD-01",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts + packages/office/tests/docx-word-wave2-parity.test.ts",
    "oldCase": "Native semantic counterpart of exports current Kernel ruby, art borders, bibliography, template and page/story settings and reopens twice",
    "newPath": "tests/fidelity/macos-1to1/macos-word-kernel-parity.test.ts",
    "newCase": "MAC-NATIVE-WORD exports current Kernel ruby, art borders, bibliography, template and page/story settings and reopens twice",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-GUARD-02",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "Native semantic counterpart of preserves native tracking, compare and protection from current Kernel transactions",
    "newPath": "tests/fidelity/macos-1to1/macos-word-kernel-parity.test.ts",
    "newCase": "MAC-NATIVE-WORD preserves native tracking, compare and protection from current Kernel transactions",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-01",
    "oldPath": "packages/office/tests/docx-word-wave2-parity.test.ts",
    "oldCase": "bibliography sources, 5 citation styles and native customXml roundtrip strictly twice with undo",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-WAVE2 bibliography retains both sources, all five precise styles, native customXml relationships and atomic Undo across two strict reopens",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-02",
    "oldPath": "packages/office/tests/docx-word-wave2-parity.test.ts",
    "oldCase": "XE/INDEX, TA/TOA and advanced nested Word fields roundtrip strictly twice",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-WAVE2 XE/INDEX, TA/TOA, IF and CHINESENUM3 retain every instruction through two strict native reopens",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-03",
    "oldPath": "packages/office/tests/docx-word-wave2-parity.test.ts",
    "oldCase": "picture bullets (drawing export + VML pict import) and numbering style links roundtrip strictly twice with undo",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-WAVE2 picture bullets retain original numbering links, pStyle/isLgl, DrawingML/VML and Undo through two strict reopens",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-04",
    "oldPath": "packages/office/tests/docx-word-wave2-parity.test.ts",
    "oldCase": "attached template, art page borders up to 31pt, WordArt gradient/3D and cover page roundtrip strictly twice",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-WAVE2 template links, four 31pt art borders and gradient/bevel/3D WordArt survive two strict native reopens, unsafe URI rejection and cover removal Undo",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-05",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "page background, vertical alignment, line numbers, theme, document properties and protection roundtrip strictly twice with undo",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-1TO1 page background, section line numbers, complete document properties, theme and protection strictly reopen twice and undo together",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-06",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "ruby phonetic guide, drop cap, classic and w14 text effects, East Asian layout and fit text roundtrip strictly twice",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-1TO1 ruby options, exact drop-cap dimensions, native/w14 effects, East Asian compression and fitText preserve pure UTF-16 through two strict reopens",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-07",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "table diagonal borders, splitWordTable, rowspan split rejection and undo roundtrip strictly",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-1TO1 two diagonal cell borders and independent split-table grids strictly reopen; vertical merges reject split and sort atomically",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-08",
    "oldPath": "packages/office/tests/docx-word-gap-closure.test.ts",
    "oldCase": "selection pane rename, hide/show, and z-order reorder roundtrip cleanly to DOCX and undo",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-GAP selection names, hidden visibility and relativeHeight survive native reopen and restore both original layer values on Undo",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-09",
    "oldPath": "packages/office/tests/docx-word-gap-closure.test.ts",
    "oldCase": "reorderWordNodes sorts paragraphs and table rows atomically, rejects merged rows, and text<->table roundtrips cleanly",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-GAP sorted paragraphs, native table row order and text conversion preserve original Undo and strict reopen assertions",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-10",
    "oldPath": "packages/office/tests/docx-word-gap-closure.test.ts",
    "oldCase": "resolved and reopened Word comment threads roundtrip cleanly with w15:done flags",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-GAP current Kernel comments create a reply, resolve to done=1, strictly reopen, reopen to done=0 and retain the reply",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-11",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "compareWordDocuments generates validated native tracked revisions that export and strictly reopen",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-1TO1 comparison preserves title, tracked revisions and the author through a strict native reopen and a single Undo",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-12",
    "oldPath": "packages/office/tests/docx-word-gap-closure.test.ts",
    "oldCase": "double strikethrough, extended underlines, hidden text, position, emphasis, character borders, and OpenType w14 features survive strict import, edits, undo and two native reopens",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-GAP advanced character properties retain every exact original XML assertion after a current Kernel prefix edit, two strict reopens and Undo",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-13",
    "oldPath": "packages/office/tests/docx-word-gap-closure.test.ts",
    "oldCase": "invalid character position fails with InvalidDocument and unknown w14 element preserves natively in compatible mode",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-GAP invalid native position is rejected, while mixed unknown w14 content rejects strictly and preserves compatible native effects",
    "variants": 1
  },
  {
    "id": "MAC-NATIVE-EXACT-14",
    "oldPath": "tests/browser/word-floating-compatibility-cases.ts",
    "oldCase": "floating text edits in place without an automatic settings form, with clean source, undo and editable native reopen",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-FLOATING-TEXT current textbox stories remain editable at both Unicode ends through two strict native reopens and serialize clean source",
    "variants": 1
  },
  {
    "id": "MAC-FIND-EXACT",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "wildcard and special-character findWordText and replacements work accurately",
    "newPath": "tests/fidelity/macos-1to1/macos-word-find-parity.test.ts",
    "newCase": "MAC-WORD-FIND retains the original wildcard",
    "variants": 1
  },
  {
    "id": "MAC-DATE-EXISTING",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "formatWordDatePicture formats Chinese and ISO DATE/TIME field switches accurately",
    "newPath": "tests/fidelity/layout-render/word-v3-fields-eval.test.ts",
    "newCase": "formats Chinese and ISO DATE/TIME without depending on the machine locale",
    "variants": 1
  },
  {
    "id": "MAC-THEME-PAINT",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "page background, vertical alignment, line numbers, theme, document properties and protection roundtrip strictly twice with undo",
    "newPath": "tests/fidelity/macos-1to1/macos-word-theme-parity.test.ts",
    "newCase": "macOS Word theme changes repaint bound text",
    "variants": 1
  },
  {
    "id": "MAC-WRAP-CLOSURE",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "centered floating objects exclude each line on both sides without changing source table/drawing/image pages/continuous",
    "newPath": "tests/fidelity/macos-1to1/macos-word-wrap-parity.test.ts",
    "newCase": "MAC-WORD-WRAP current",
    "variants": 6
  },
  {
    "id": "MAC-COMP-MIME",
    "oldPath": "packages/office/tests/docx-comments.test.ts",
    "oldCase": "modern Word threads retain precise anchors, rich replies, authors, UTC dates and durable identities across edits and two native reopens (macOS MIME and reference assertions added in a7d363b3)",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-COMP-01 emits the four exact Word extension MIME types", "additionalCases": ["MAC-COMP-01 retains emoji range"],
    "variants": 1
  },
  {
    "id": "MAC-COMP-POINT",
    "oldPath": "packages/office/tests/docx-comments.test.ts",
    "oldCase": "every message in multiple ranged and point threads gets one reference without duplicating the root range",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-COMP-01 emits the four exact Word extension MIME types",
    "variants": 1
  },
  {
    "id": "MAC-UI-12",
    "oldPath": "packages/office/tests/docx-comments.test.ts + docs/native-office-macos-acceptance.md",
    "oldCase": "point comment editing counterpart of the macOS per-message native reference regression",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS COMP-01: caret and empty-paragraph point comments keep body source unchanged through reply, resolve and undo",
    "variants": 1
  },
  {
    "id": "MAC-PPT-GLYPH",
    "oldPath": "tests/browser/presentation.spec.ts",
    "oldCase": "macOS font diagnostics exclude fullwidth whitespace and preserve actual source font roles",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-fonts.test.ts",
    "newCase": "MAC-PPT-FONT audits real CJK glyphs",
    "variants": 1
  },
  {
    "id": "MAC-PPT-DEFAULT-FONT",
    "oldPath": "docs/native-office-macos-acceptance.md",
    "oldCase": "2026-11-25: SDK defaults are not reported as document-requested font substitutions",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-fonts.test.ts",
    "newCase": "MAC-PPT-FONT keeps SDK defaults",
    "variants": 1
  },
  {
    "id": "MAC-POINT-KERNEL",
    "oldPath": "packages/office/tests/docx-comments.test.ts",
    "oldCase": "permanent gap counterpart of the macOS ranged and point thread regression",
    "newPath": "tests/fidelity/core-contracts/kernel-item-point-anchors.test.ts",
    "newCase": "protects both permanent gap items",
    "variants": 1
  },
  {
    "id": "MAC-POINT-NATIVE",
    "oldPath": "packages/office/tests/docx-comments.test.ts",
    "oldCase": "native point threads retain their exact gap after import, editing, undo and reopening",
    "newPath": "tests/fidelity/macos-1to1/macos-word-native-assertions.test.ts",
    "newCase": "MAC-COMP-01 imported text and empty-paragraph points remain permanent gaps that follow current edits and native reopens",
    "variants": 1
  },
  {
    "id": "MAC-QUICKPARTS-KERNEL",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "Quick Parts migration follow-up: merged cells, named styles, paragraph/run semantics and atomic invalid-content rejection",
    "newPath": "tests/fidelity/macos-1to1/macos-core-word-building-blocks.test.ts",
    "newCase": "MAC-QUICKPARTS",
    "variants": 4
  },
  {
    "id": "MAC-QUICKPARTS-NATIVE",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "Quick Parts migration follow-up: native source assertions after two strict reopens and Undo",
    "newPath": "tests/fidelity/macos-1to1/macos-office-word-building-blocks.test.ts",
    "newCase": "MAC-QUICKPARTS native",
    "variants": 1
  },
  {
    "id": "MAC-FLOAT-COLD-HINTS",
    "oldPath": "tests/browser/word-floating-compatibility-cases.ts",
    "oldCase": "floating-table migration follow-up: durable negative hints preserve bounded cold reads through local/remote edits, resurrection and history",
    "newPath": "tests/fidelity/macos-1to1/macos-word-table-hints.test.ts",
    "newCase": "MAC-WORD-HINT",
    "variants": 4
  },
  {
    "id": "MAC-UI-PROTECTION",
    "oldPath": "tests/browser/word-parity-1to1.spec.ts",
    "oldCase": "protection migration follow-up: host readonly and stale dialog submissions retain the current host permission boundary",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "newCase": "macOS protection: host readonly",
    "variants": 1
  },
  {
    "id": "MAC-UI-DEFAULT-TEMPLATE",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "default-template migration follow-up: saved settings apply to new Playground documents, reset cleanly and leave imports unchanged",
    "newPath": "tests/fidelity/workbench-parity/word-v3-default-template.test.ts",
    "newCase": "macOS default template",
    "variants": 2
  },
  {
    "id": "MAC-SHARED-SIZES-EXISTING",
    "oldPath": "tests/browser/workspace.spec.ts + docs/native-office-macos-acceptance.md",
    "oldCase": "macOS Word labels and application-specific size ranges already retained by the current shared workbench",
    "newPath": "tests/fidelity/workbench-parity/workbench-v3-foundation.test.ts",
    "newCase": "keeps native size ranges and primitive advanced marks backward compatible",
    "variants": 1
  },
  {
    "id": "MAC-SHARED-CHROME-EXISTING",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "independent SDK host, ShadowRoot native menus/dialogs and keyboard behavior already retained by current React chrome",
    "newPath": "tests/fidelity/workbench-parity/workbench-v3-foundation.test.ts",
    "newCase": "shares React chrome in ShadowRoots with native dialog/menu keyboard behavior over LAN HTTP",
    "variants": 1
  },
  {
    "id": "MAC-WORKBOOK-FONTS-EXISTING",
    "oldPath": "tests/browser/workspace.spec.ts + docs/native-office-macos-acceptance.md",
    "oldCase": "macOS shared font-menu/dialog topic already retained by current Workbook: hosted loading, reversible hover and distinct font roles",
    "newPath": "tests/fidelity/workbench-parity/workbook-v3-daily-workbench.test.ts",
    "newCase": "uses grouped C06 font input, loads committed hosted fonts, restores hover without source history",
    "variants": 1
  },
  {
    "id": "MAC-PPT-FONTS-EXISTING",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "macOS shared font-menu/dialog topic already retained by current Presentation: late authorized fonts before direct combo/dialog commits",
    "newPath": "tests/fidelity/workbench-parity/presentation-v3-sdk-workbench.test.ts",
    "newCase": "loads late authorized fonts before direct combo and dialog commits while preserving the active input",
    "variants": 1
  },
  {
    "id": "MAC-HIDDEN-REFLOW",
    "oldPath": "tests/browser/word-gap-closure.spec.ts",
    "oldCase": "hidden-text migration follow-up: active and measured offscreen geometry changes only in the marked view; physical print remains hidden",
    "newPath": "tests/fidelity/macos-1to1/macos-word-view-review.test.ts",
    "newCase": "MAC-WORD-VIEW reflows visible and measured offscreen hidden text",
    "variants": 1
  },
  {
    "id": "MAC-MARKS-ZERO-DOM-EXISTING",
    "oldPath": "tests/browser/word-gap-closure.spec.ts",
    "oldCase": "ordinary mark overlays retain the current zero-body-DOM/source/history/cold-read assertions with awaited asynchronous completion",
    "newPath": "tests/fidelity/workbench-parity/word-v3-sdk-workbench.test.ts",
    "newCase": "keeps hover and formatting marks out of source/history and preserves real typing",
    "variants": 1
  },
  {
    "id": "MAC-HIDDEN-ACTIVE",
    "oldPath": "tests/browser/word-gap-closure.spec.ts",
    "oldCase": "hidden-text migration follow-up: an in-flight unit cannot publish geometry from before the view toggle",
    "newPath": "tests/fidelity/macos-1to1/macos-word-view-review.test.ts",
    "newCase": "MAC-WORD-VIEW invalidates a live hidden-text unit",
    "variants": 1
  },
  {
    "id": "MAC-THEME-PERSISTENCE",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "theme-fonts and cover migration follow-up: optional title absence, subsequent table persistence, atomic title/creator and Undo",
    "newPath": "tests/fidelity/macos-1to1/macos-word-theme-persistence.test.ts",
    "newCase": "MAC-THEME-PERSIST keeps", "additionalCases": ["MAC-COVER-PROPERTIES commits"],
    "variants": 2
  },
  {
    "id": "MAC-COVER-PROPERTIES-NATIVE",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "cover-page metadata remains in the same transaction as its editable content, through two strict native reopens and Undo",
    "newPath": "tests/fidelity/macos-1to1/macos-word-cover-properties.test.ts",
    "newCase": "MAC-COVER-PROPERTIES exports",
    "variants": 1
  },
  {
    "id": "MAC-AUTOTEXT-STORAGE",
    "oldPath": "packages/editor/src/word-template-controls.ts",
    "oldCase": "COMMON-02/03/05 saved AutoText library: validated plain-text preferences, escaped paragraph content and storage failure handling",
    "newPath": "tests/fidelity/workbench-parity/word-v3-auto-text.test.ts",
    "newCase": "macOS AutoText",
    "variants": 2
  },
  {
    "id": "MAC-AUTOTEXT-WORKBENCH",
    "oldPath": "packages/editor/src/word-template-controls.ts",
    "oldCase": "saved selection AutoText, new-document reuse, native reopening, deletion and invalid-storage rejection through current workbench",
    "newPath": "tests/fidelity/workbench-parity/word-v3-auto-text-browser.test.ts",
    "newCase": "macOS AutoText",
    "variants": 3
  },
  {
    "id": "MAC-DOCX-COMPARISON",
    "oldPath": "apps/playground/src/WordParityOverlays.tsx",
    "oldCase": "WordCompareDialog selects a revised DOCX, imports it and produces a titled native comparison; current host handles file authorization and codecs",
    "newPath": "tests/fidelity/workbench-parity/word-v3-compare-document.test.ts",
    "newCase": "macOS comparison reads a real revised DOCX",
    "variants": 1
  },
  {
    "id": "MAC-DOCX-COMPARISON-KERNEL",
    "oldPath": "packages/office/tests/docx-word-parity-1to1.test.ts",
    "oldCase": "comparison migration follow-up: revision-vector rejection and titled tracked changes use one current atomic history step",
    "newPath": "tests/fidelity/macos-1to1/macos-word-comparison.test.ts",
    "newCase": "MAC-WORD-COMPARE refuses a stale comparison",
    "variants": 1
  },
  {
    "id": "MAC-DOCX-COMPARISON-READER",
    "oldPath": "apps/playground/src/WordParityOverlays.tsx",
    "oldCase": "comparison migration follow-up: host file budgets/cancellation and ordered body text use isolated current Kernel source, excluding auxiliary stories",
    "newPath": "tests/fidelity/macos-1to1/macos-word-comparison-reader.test.ts",
    "newCase": "MAC-WORD-COMPARE-DOCX",
    "variants": 2
  },
  {
    "id": "MAC-PAGES",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "05-long-page-break.docx physical pages, all body paragraphs and inline page break",
    "newPath": "tests/fidelity/macos-1to1/macos-word-pages.test.ts",
    "variants": 1,
    "newCase": "MAC-PAGES"
  },
  {
    "id": "MAC-NAV",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "Word preview keeps separate paper geometry after editing and repeated mode switches, and navigation scrolls to measured paper",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 2,
    "newCase": "MAC-NAV"
  },
  {
    "id": "MAC-READ",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "Word reading navigation keeps precise UTF-16 ranges and leaves history unchanged",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-READ finds"
  },
  {
    "id": "MAC-READ-WORKSPACE",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "Word preview exposes find, heading navigation and statistics without entering editing",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-READ finds"
  },
  {
    "id": "MAC-READ-PUBLIC",
    "oldPath": "tests/browser/workbench.spec.ts",
    "oldCase": "public Word reading commands follow the active preview or editor without changing source or history",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-READ-PUBLIC routes"
  },
  {
    "id": "MAC-PARAGRAPH",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "native paragraph dialog shows current values, cancels without an edit and converts character and line units in one undo",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-PARAGRAPH"
  },
  {
    "id": "MAC-FONT-EDIT",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "font dialog edits underline color and character scale with native reopen, preview and undo",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-FONT keeps"
  },
  {
    "id": "MAC-GROUP",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "Word selection pane selects grouped objects and deletes ancestors once with atomic undo",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-GROUP"
  },
  {
    "id": "MAC-OBJECT",
    "oldPath": "packages/editor/src/react-office/OfficeRibbon.tsx",
    "oldCase": "图片格式、图表设计与原生属性",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-OBJECT"
  },
  {
    "id": "MAC-CLIPBOARD",
    "oldPath": "packages/editor/src/rich-text.ts",
    "oldCase": "Word 对象右键剪切、复制、删除与编辑文字",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-CLIPBOARD"
  },
  {
    "id": "MAC-PPT-SHOW",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "PowerPoint starts a read-only slide show from the current slide or the beginning",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "variants": 1,
    "newCase": "MAC-PPT-SHOW skips"
  },
  {
    "id": "MAC-CHROME-WORD",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "the SDK Office ribbon owns its styles, preview behavior and independent instance navigation",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-CHROME-WORD"
  },
  {
    "id": "MAC-CHROME-PPT",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "the SDK Office ribbon owns its styles, preview behavior and independent instance navigation",
    "newPath": "tests/fidelity/workbench-parity/presentation-v3-sdk-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-CHROME-PPT"
  },
  {
    "id": "MAC-CHROME-EXCEL",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "the SDK Office ribbon owns its styles, preview behavior and independent instance navigation",
    "newPath": "tests/fidelity/workbench-parity/workbook-v3-daily-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-CHROME-EXCEL"
  },
  {
    "id": "MAC-XLSX-ZOOM",
    "oldPath": "tests/browser/workbook-playground.spec.ts",
    "oldCase": "Playground Excel zoom resizes the grid and keeps pointer selection and formula editing aligned",
    "newPath": "tests/fidelity/workbench-parity/workbook-v3-daily-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-XLSX-ZOOM"
  },
  {
    "id": "MAC-XLSX-NUMBER",
    "oldPath": "packages/editor/tests/office-appearance-commands.test.ts",
    "oldCase": "Office numeric presets preserve content, export the chosen format and restore the source in one undo",
    "newPath": "tests/fidelity/workbench-parity/workbook-v3-daily-workbench.test.ts",
    "variants": 12,
    "newCase": "MAC-XLSX-NUMBER"
  },
  {
    "id": "MAC-XLSX-RESAVE",
    "oldPath": "packages/office/tests/xlsx-excel-resave.test.ts",
    "oldCase": "desktop Excel save metadata",
    "newPath": "tests/fidelity/macos-1to1/macos-excel-resave.test.ts",
    "variants": 1,
    "newCase": "desktop Excel save metadata"
  },
  {
    "id": "MAC-XLSX-INVALID",
    "oldPath": "packages/office/tests/xlsx-excel-resave.test.ts",
    "oldCase": "rejects unsupported Excel",
    "newPath": "tests/fidelity/macos-1to1/macos-excel-resave.test.ts",
    "variants": 5,
    "newCase": "rejects unsupported Excel"
  },
  {
    "id": "MAC-XLSX-MERGE",
    "oldPath": "packages/office/tests/xlsx-excel-resave.test.ts",
    "oldCase": "matches desktop Excel when deleting the leading merged",
    "newPath": "tests/fidelity/macos-1to1/macos-excel-resave.test.ts",
    "variants": 2,
    "newCase": "matches desktop Excel when deleting the leading merged"
  },
  {
    "id": "MAC-OFFICE-REOPEN",
    "oldPath": "docs/native-office-macos-acceptance.md",
    "oldCase": "2026-11-24 public DOCX, PPTX and XLSX import, export and SDK reopen",
    "newPath": "tests/fidelity/macos-1to1/macos-office-roundtrip.test.ts",
    "variants": 41,
    "newCase": "MAC-OFFICE-REOPEN"
  },
  {
    "id": "MAC-ISOLATION",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "the SDK Office ribbon owns its styles, preview behavior and independent instance navigation",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-ISOLATION"
  },
  {
    "id": "MAC-XLSX-DIALOG",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "Excel workspace opens its native modal above hidden SDK panels and formula buttons use the shared history",
    "newPath": "tests/fidelity/workbench-parity/workbook-v3-daily-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-XLSX-DIALOG"
  },
  {
    "id": "MAC-SHAPE-TEXT",
    "oldPath": "packages/editor/src/word-drawing-controls.ts",
    "oldCase": "editSelectedText creates missing shape text with setWordDrawingText",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-SHAPE-TEXT"
  },
  {
    "id": "MAC-SHAPE-RIBBON",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "Word shape selection exposes its contextual format tab and edits text on the page",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-SHAPE-RIBBON"
  },
  {
    "id": "MAC-COPY-PARAGRAPHS",
    "oldPath": "packages/editor/src/word-drawing-controls.ts",
    "oldCase": "Copy each selected root with copyWordDrawing at its original parent",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-COPY-PARAGRAPHS"
  },
  {
    "id": "MAC-RELATIVE-GROUP",
    "oldPath": "tests/browser/word-drawing-size-cases.ts",
    "oldCase": "R17 ungrouping a relative canvas materializes the displayed extent with one undo",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "MAC-RELATIVE-GROUP"
  },
  {
    "id": "MAC-PPT-SHOW-KEYS",
    "oldPath": "apps/playground/src/SlideShow.tsx",
    "oldCase": "Ignore metaKey, ctrlKey and altKey when navigating slides",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "variants": 1,
    "newCase": "MAC-PPT-SHOW-LABEL"
  },
  {
    "id": "MAC-PPT-SHOW-LABEL",
    "oldPath": "apps/playground/src/SlideShow.tsx",
    "oldCase": "Show the playable slide index, count and slide name in the live header",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "variants": 1,
    "newCase": "MAC-PPT-SHOW-LABEL"
  },
  {
    "id": "MAC-WORD-CHAR-GRID",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "扩展汉字和变体选择符占一格",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 1,
    "newCase": "supplementary Han character"
  },
  {
    "id": "MAC-WORD-FULLWIDTH",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "兼容模式 14／15 居中自动表格",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 2,
    "newCase": "seventh-character wrap"
  },
  {
    "id": "MAC-WORD-CELL-AUTOFIT",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "自动列宽与固定列宽",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 1,
    "newCase": "redistributes automatic cell widths"
  },
  {
    "id": "MAC-WORD-HEADER-COLUMNS",
    "oldPath": "tests/browser/pagination.spec.ts",
    "oldCase": "双栏重复表头",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 1,
    "newCase": "48-row table header"
  },
  {
    "id": "MAC-WORD-DUAL-WRAP",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "两个相邻浮动对象的绕排",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 1,
    "newCase": "both adjacent 72pt shapes"
  },
  {
    "id": "MAC-WORD-BODY-FIELDS",
    "oldPath": "tests/browser/word-parity-wave2.spec.ts",
    "oldCase": "表外公式及过期缓存",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 1,
    "newCase": "evaluates body formulas"
  },
  {
    "id": "MAC-WORD-MARGIN",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "纸张左侧选行与反向光标",
    "newPath": "tests/fidelity/macos-1to1/macos-render-word-parity.test.ts",
    "variants": 4,
    "newCase": "selects wrapped lines"
  },
  {
    "id": "MAC-WORD-BOX-LINK",
    "oldPath": "packages/core/src/session/word-drawing-edit.ts",
    "oldCase": "剪贴文本框中的书签链接",
    "newPath": "tests/fidelity/office-codec/word-v3-textbox-copy.test.ts",
    "variants": 2,
    "newCase": "preserves textbox bookmark"
  },
  {
    "id": "MAC-WORD-NARROW-FONT",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "390px 字体输入与键盘导航",
    "newPath": "tests/fidelity/macos-1to1/word-macos-parity-workbench.test.ts",
    "variants": 1,
    "newCase": "narrow font picker"
  },
  {
    "id": "MAC-XLSX-HOST-FONT",
    "oldPath": "tests/browser/workbook-preview.spec.ts",
    "oldCase": "宿主授权字体首次加载",
    "newPath": "tests/fidelity/workbench-parity/workbook-v3-daily-workbench.test.ts",
    "variants": 1,
    "newCase": "loads a hosted alias once"
  },
  {
    "id": "MAC-XLSX-PDF",
    "oldPath": "tests/browser/workbook-print.spec.ts",
    "oldCase": "SDK 输出的实际 PDF 页数与内容",
    "newPath": "tests/fidelity/macos-1to1/macos-office-output.test.ts",
    "variants": 1,
    "newCase": "MAC-XLSX-PDF"
  },
  {
    "id": "MAC-XLSX-BLANK-GRID",
    "oldPath": "packages/render/src/workbook/grid-projection.ts",
    "oldCase": "空白网格的视觉延伸",
    "newPath": "tests/fidelity/workbench-parity/workbook-v3-daily-workbench.test.ts",
    "variants": 2,
    "newCase": "visible blank Excel grid"
  },
  {
    "id": "MAC-PPT-REPORT",
    "oldPath": "tests/browser/presentation.spec.ts",
    "oldCase": "PowerPoint 输出页码、标签与域值",
    "newPath": "tests/fidelity/macos-1to1/macos-office-output.test.ts",
    "variants": 2,
    "newCase": "MAC-PPT-REPORT"
  },
  {
    "id": "MAC-PPT-LEADING",
    "oldPath": "tests/browser/presentation.spec.ts",
    "oldCase": "布局占位符、行距及自动适应",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "variants": 2,
    "newCase": "inherits a rounded placeholder"
  },
  {
    "id": "MAC-PPT-MIXED-FONTS",
    "oldPath": "tests/browser/presentation.spec.ts",
    "oldCase": "中西文混排与合成粗体",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "variants": 2,
    "newCase": "Latin/CJK fallback"
  },
  {
    "id": "MAC-PPT-DRAG-SCREEN",
    "oldPath": "tests/browser/presentation-editor.spec.ts",
    "oldCase": "组内文字的屏幕位移",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "variants": 1,
    "newCase": "MAC-PPT-TINY"
  },
  {
    "id": "MAC-PPT-IME-STALE",
    "oldPath": "tests/browser/presentation-editor.spec.ts",
    "oldCase": "输入法冲突和缩略图异步刷新",
    "newPath": "tests/fidelity/workbench-parity/presentation-v3-sdk-workbench.test.ts",
    "variants": 1,
    "newCase": "unmappable real IME"
  },
  {
    "id": "MAC-PPT-FONT-HISTORY",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "字体框改变字形与撤销重做",
    "newPath": "tests/fidelity/workbench-parity/presentation-v3-sdk-workbench.test.ts",
    "variants": 1,
    "newCase": "glyphs with the font field"
  },
  {
    "id": "MAC-PPT-FULLSCREEN",
    "oldPath": "tests/browser/workspace.spec.ts",
    "oldCase": "宿主和 ShadowRoot 内放映",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "variants": 2,
    "newCase": "tracks real fullscreen"
  },
  {
    "id": "MAC-PPT-CHART-LABELS",
    "oldPath": "packages/render/src/presentation/chart.ts",
    "oldCase": "原生图表标题与文字",
    "newPath": "tests/fidelity/macos-1to1/macos-presentation-parity.test.ts",
    "variants": 1,
    "newCase": "slide 2 chart title"
  }
] as const;
