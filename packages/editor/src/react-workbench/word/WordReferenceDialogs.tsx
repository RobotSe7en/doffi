import { useEffect, useState, type ReactElement } from "react";
import { DocumentError, wordNativeText, type WordMetadata, type WordTocOptions } from "@doffi/core";
import { wordV3PageLabel, wordV3NodePage, tokenizeWordFieldArgs } from "@doffi/render";
import type { WorkbenchCommandSpec } from "../command-registry.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { WordField, WordFlag, wordOptions } from "./WordFields.js";
import { wordParityPoint } from "./word-parity-targets.js";

export const referenceBindings = {
  "w:insertFootnote": "insert-footnote",
  "w:insertEndnote": "insert-endnote",
  "w:nextFootnote": "next-footnote",
  "w:showNotes": "notes",
  "w:bookmarks": "bookmarks",
  "w:crossReference": "cross-reference",
  "w:caption": "caption",
  "w:insertTof": "insert-tof",
  wordAddTextMenu: "toc-level",
};
const labels: Readonly<Record<string, string>> = {
  "insert-footnote": "插入脚注",
  "insert-endnote": "插入尾注",
  notes: "显示备注",
  bookmarks: "书签",
  "cross-reference": "交叉引用",
  caption: "插入题注",
  "insert-tof": "插入表目录",
  "insert-toc": "自定义目录",
  "toc-level": "添加文字",
};
async function jump(r: WordWorkbenchRuntime, point: { chunkId: string; nodeId: string; offset: number }) {
  await r.editor.canvas.jumpToNode(point.nodeId, point.chunkId);
  r.editor.selection.set(point);
  r.editor.changedSelection();
}
export function wordReferenceSpecs(r: WordWorkbenchRuntime): readonly WorkbenchCommandSpec[] {
  const e = r.editor;
  return [
    ...Object.entries(labels).map(([id, label]) => ({
      id,
      label,
      editing: true,
      enabled: () => id === "notes" || !!e.selection.range,
      run: () => r.openDialog(id),
    })),
    {
      id: "next-footnote",
      label: "下一条脚注",
      enabled: () => !!e.session.getStyles().word.noteTargets?.length,
      run: async () => {
        const notes = e.session.getNotes().filter((note) => note.kind === "footnote");
        if (!notes.length) throw new DocumentError("InvalidOperation", "正文中没有脚注。");
        const active = wordParityPoint(r);
        const chunks = e.session.getStyles().word.chunks;
        const owner = chunks.findIndex((chunk) => chunk.chunkId === active.chunkId);
        const positions = new Map(chunks.map((chunk, i) => [chunk.chunkId, i]));
        for (const note of notes) {
          if ((positions.get(note.chunkId) ?? 0) < owner) continue;
          const p = await e.session.noteReference(note.noteId);
          if (
            p.chunkId !== active.chunkId ||
            (p.nodeId !== active.nodeId &&
              (e.session.getChunk(p.chunkId)?.nodes.get(p.nodeId)?.from ?? 0) >
                (e.session.getChunk(active.chunkId)?.nodes.get(active.nodeId)?.from ?? 0)) ||
            (p.nodeId === active.nodeId && p.offset > active.offset)
          )
            return jump(r, p);
        }
        await jump(r, await e.session.noteReference(notes[0]!.noteId));
      },
    },
    {
      id: "remove-toc",
      label: "删除目录",
      editing: true,
      enabled: () => r.directories.some((d) => d.id === r.directoryId && ["目录", "图表目录"].includes(d.label)),
      run: () => e.run(() => e.session.removeToc(r.directoryId)),
    },
  ];
}
export function WordReferenceDialog({ runtime: r }: { readonly runtime: WordWorkbenchRuntime }):ReactElement|null {
  const id = r.dialog!;
  if (["insert-footnote", "insert-endnote", "notes"].includes(id)) return <NoteDialog runtime={r} />;
  if (["bookmarks", "cross-reference"].includes(id)) return <Bookmarks runtime={r} />;
  if (labels[id]) return <Directory runtime={r} />;
  return null;
}
function NoteDialog({ runtime: r }: { readonly runtime: WordWorkbenchRuntime }): ReactElement {
  const session = r.editor.session,
    id = r.dialog!,
    word = session.getStyles().word.metadata.word;
  const [notes] = useState(() => session.getNotes());
  const [action, setAction] = useState(id === "notes" ? (notes.length ? "edit" : "options") : "insert");
  const [noteId, setNoteId] = useState(notes[0]?.noteId ?? ""),
    [text, setText] = useState(""),
    [mark, setMark] = useState("");
  const [kind, setKind] = useState<"footnote" | "endnote">(
    id === "insert-endnote" ? "endnote" : notes[0]?.kind && id === "notes" ? notes[0].kind : "footnote",
  );
  const [separator, setSeparator] = useState<"separator" | "continuationSeparator" | "continuationNotice">("separator");
  type Options = NonNullable<WordMetadata["footnoteOptions"]>;
  const settings = (key: typeof kind): Options =>
    key === "footnote" ? (word?.footnoteOptions ?? {}) : (word?.endnoteOptions ?? {});
  const [opts, setOpts] = useState<Options>(() => settings(kind));
  useEffect(() => {
    if (action !== "edit" || !noteId) return;
    let active = true;
    void session.readNote(noteId).then(
      (note) => {
        if (active) setText(note.text);
      },
      (error) => {
        if (active) r.report(error);
      },
    );
    return () => {
      active = false;
    };
  }, [action, noteId, r, session]);
  const about = action === "options" || action === "separator";
  return (
    <WordDialogFrame
      runtime={r}
      slot={id}
      title={labels[id]!}
      onSubmit={async () => {
        if (action === "insert") {
          const p = wordParityPoint(r);
          await session.insertNote(p, p.offset, kind, text, mark || undefined);
          r.editor.selection.set({ ...p, offset: p.offset + 1 });
        } else if (action === "options") await session.setNoteOptions(kind, opts);
        else if (action === "separator") await session.setNoteSeparator(kind, separator, text);
        else if (action === "remove") await session.removeNote(noteId);
        else if (action === "jump") await jump(r, await session.noteReference(noteId));
        else await session.editNote(noteId, text);
      }}
    >
      <WordField
        label="注释操作"
        value={action}
        onChange={(value) => {
          setAction(value);
          setText("");
        }}
      >
        <option value="insert">插入</option>
        {notes.length > 0 && (
          <>
            <option value="edit">编辑</option>
            <option value="jump">转到引用</option>
            <option value="remove">移除</option>
          </>
        )}
        <option value="options">编号与位置</option>
        <option value="separator">分隔线</option>
      </WordField>
      {about || action === "insert" ? (
        <WordField
          label="注释类型"
          value={kind}
          onChange={(v) => {
            setKind(v as typeof kind);
            setOpts(settings(v as typeof kind));
          }}
        >
          {wordOptions([
            ["footnote", "脚注"],
            ["endnote", "尾注"],
          ])}
        </WordField>
      ) : (
        <WordField label="选择注释" value={noteId} onChange={setNoteId}>
          {wordOptions(
            notes.map((note, i) => [
              note.noteId,
              (note.kind === "footnote" ? "脚注 " : "尾注 ") + (note.customMark || String(i + 1)),
            ]),
          )}
        </WordField>
      )}
      {action === "options" && (
        <>
          <WordField
            label="编号格式"
            value={opts.format ?? (kind === "footnote" ? "decimal" : "lowerRoman")}
            onChange={(v) => setOpts({ ...opts, format: v as NonNullable<Options["format"]> })}
          >
            {wordOptions([
              ["decimal", "1, 2, 3"],
              ["lowerRoman", "i, ii, iii"],
              ["upperRoman", "I, II, III"],
              ["lowerLetter", "a, b, c"],
              ["upperLetter", "A, B, C"],
              ["chicago", "*, †, ‡"],
            ])}
          </WordField>
          <WordField
            label="起始编号"
            type="number"
            min={1}
            step="1"
            value={String(opts.start ?? 1)}
            onChange={(v) => setOpts({ ...opts, start: Number(v) })}
          />
          <WordField
            label="编号方式"
            value={opts.restart ?? "continuous"}
            onChange={(v) => setOpts({ ...opts, restart: v as NonNullable<Options["restart"]> })}
          >
            {wordOptions([
              ["continuous", "连续"],
              ["eachSect", "每节重新编号"],
              ["eachPage", "每页重新编号"],
            ])}
          </WordField>
          <WordField
            label="注释位置"
            value={opts.position ?? (kind === "footnote" ? "pageBottom" : "docEnd")}
            onChange={(v) => setOpts({ ...opts, position: v as NonNullable<Options["position"]> })}
          >
            {wordOptions(
              kind === "footnote"
                ? [
                    ["pageBottom", "页面底端"],
                    ["beneathText", "文字下方"],
                  ]
                : [
                    ["docEnd", "文档结尾"],
                    ["sectEnd", "节的结尾"],
                  ],
            )}
          </WordField>
        </>
      )}
      {action === "separator" && (
        <WordField label="分隔线类型" value={separator} onChange={(v) => setSeparator(v as typeof separator)}>
          {wordOptions([
            ["separator", "分隔线"],
            ["continuationSeparator", "延续分隔线"],
            ["continuationNotice", "延续标记"],
          ])}
        </WordField>
      )}
      {action === "insert" && <WordField label="自定义标记" value={mark} onChange={setMark} />}
      {["insert", "edit", "separator"].includes(action) && (
        <WordField label={action === "separator" ? "分隔线文字" : "注释文字"} value={text} onChange={setText} />
      )}
    </WordDialogFrame>
  );
}
function Bookmarks({ runtime: r }: { readonly runtime: WordWorkbenchRuntime }): ReactElement {
  const e = r.editor,
    session = e.session,
    id = r.dialog!,
    cross = id === "cross-reference";
  const targets = session.getStyles().word.bookmarkTargets ?? {},
    names = Object.keys(targets);
  const [action, setAction] = useState(cross ? "REF" : "insert"),
    [name, setName] = useState(""),
    [existing, setExisting] = useState(names[0] ?? "");
  return (
    <WordDialogFrame
      runtime={r}
      slot={id}
      title={labels[id]!}
      onSubmit={async () => {
        if (action === "insert") {
          const range = e.selection.ordered();
          if (!range) throw new DocumentError("InvalidOperation", "请选择书签范围。");
          await session.insertBookmark(range[0], range[0].offset, range[1].offset, name, range[1]);
          e.selection.set(await session.bookmarkPosition(name));
        } else if (action === "jump") await jump(r, await session.bookmarkPosition(existing));
        else if (action === "rename") await session.renameBookmark(existing, name);
        else if (action === "remove") await session.removeBookmark(existing);
        else {
          const p = wordParityPoint(r),
            target = targets[existing];
          if (!target) throw new DocumentError("InvalidOperation", "请选择书签。");
          const label = wordV3PageLabel(
            session,
            e.canvas.layout,
            wordV3NodePage(e.canvas.layout, target.chunkId, target.startNodeId, target.blockNodeId),
          );
          await session.insertCrossReference(p, p.offset, existing, action === "REF" ? "REF" : "PAGEREF", label);
        }
      }}
    >
      <WordField label={cross ? "引用内容" : "书签操作"} value={action} onChange={setAction}>
        {wordOptions(
          cross
            ? [
                ["REF", "书签文字"],
                ["PAGEREF", "页码"],
              ]
            : [
                ["insert", "添加"],
                ["jump", "定位"],
                ["rename", "重命名"],
                ["remove", "删除"],
              ],
        )}
      </WordField>
      {action !== "insert" && (
        <WordField label="选择书签" value={existing} onChange={setExisting}>
          {names.length ? wordOptions(names.map((n) => [n, n])) : <option value="">无书签</option>}
        </WordField>
      )}
      {["insert", "rename"].includes(action) && <WordField label="书签名" value={name} onChange={setName} required />}
    </WordDialogFrame>
  );
}
function Directory({ runtime: r }: { readonly runtime: WordWorkbenchRuntime }): ReactElement {
  const id = r.dialog!,
    e = r.editor,
    session = e.session,
    figures = id === "insert-tof";
  const [label, setLabel] = useState("图"),
    [text, setText] = useState(""),
    [levels, setLevels] = useState("3"),
    [leader, setLeader] = useState<NonNullable<WordTocOptions["leader"]>>("dots"),
    [show, setShow] = useState(true);
  return (
    <WordDialogFrame
      runtime={r}
      slot={id}
      title={labels[id]!}
      onSubmit={async () => {
        const p = wordParityPoint(r);
        if (id === "caption") return session.insertCaption(p, label, text);
        if (id === "toc-level")
          return session.setParagraphProperties(p, { outlineLevel: levels === "0" ? null : Number(levels) - 1 });
        const page = (chunkId: string, nodeId: string) =>
          show ? wordV3PageLabel(session, e.canvas.layout, wordV3NodePage(e.canvas.layout, chunkId, nodeId)) : "";
        const lines = figures
          ? []
          : session
              .readOutline()
              .filter((heading) => heading.level <= Number(levels))
              .map((heading) => ({
                targetNodeId: heading.nodeId,
                text: heading.title,
                level: heading.level,
                pageLabel: page(heading.chunkId, heading.nodeId),
              }));
        if (figures) {
          const ids = session
            .getStyles()
            .word.chunks.filter(
              (chunk) => chunk.sectionIndex !== undefined && Object.hasOwn(chunk.seqEffects ?? {}, label),
            )
            .map((chunk) => chunk.chunkId);
          for (const chunkId of ids) {
            const transient = !session.getChunk(chunkId);
            const [view] = await session.ensureChunksLoaded([chunkId]);
            try {
              const refs = new Set(
                view!.records.flatMap((record) => {
                  if (record.field !== "fields") return [];
                  const field = record.value as unknown as WordMetadata["fields"][number],
                    args = tokenizeWordFieldArgs(field.instruction);
                  return args[0]?.toUpperCase() === "SEQ" && args[1] === label ? [field.nodeId] : [];
                }),
              );
              for (const node of view!.nodes.values())
                if (node.runs?.some((run) => run.embed && refs.has(run.embed.source.attributes["data-node-id"] ?? "")))
                  lines.push({
                    targetNodeId: node.nodeId,
                    text: wordNativeText(node),
                    level: 1,
                    pageLabel: page(chunkId, node.nodeId),
                  });
            } finally {
              if (transient) await session.releaseReadChunks([chunkId]);
            }
          }
        }
        r.directoryId = await session.insertToc(
          p,
          p.offset,
          { lastLevel: Number(levels), showPageNumbers: show, leader, ...(figures ? { caption: label } : {}) },
          lines,
        );
        e.selection.set({ ...p, offset: p.offset + 1 });
      }}
    >
      {(id === "caption" || figures) && <WordField label="题注标签" value={label} onChange={setLabel} required />}
      {id === "caption" ? (
        <WordField label="题注文字" value={text} onChange={setText} />
      ) : id === "toc-level" ? (
        <WordField label="目录级别" value={levels} onChange={setLevels}>
          <option value="0">不在目录中显示</option>
          {wordOptions(Array.from({ length: 9 }, (_, i) => [String(i + 1), "级别 " + (i + 1)]))}
        </WordField>
      ) : (
        <>
          {!figures && (
            <WordField label="显示级别" type="number" min={1} max={9} step="1" value={levels} onChange={setLevels} />
          )}
          <WordFlag label="显示页码" checked={show} onChange={setShow} />
          <WordField
            label="制表符前导符"
            value={leader}
            disabled={!show}
            onChange={(v) => setLeader(v as typeof leader)}
          >
            {wordOptions([
              ["dots", "……"],
              ["dashes", "----"],
              ["line", "——"],
              ["none", "无"],
            ])}
          </WordField>
        </>
      )}
    </WordDialogFrame>
  );
}
