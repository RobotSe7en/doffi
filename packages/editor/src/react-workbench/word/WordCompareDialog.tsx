import { useRef, useState } from "react";
import type { ReactElement } from "react";
import { DocumentError } from "@doffi/core";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { WordField } from "./WordFields.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

export function WordCompareDialog({ runtime: r }: { readonly runtime: WordWorkbenchRuntime }): ReactElement {
  const read = r.config.onReadComparisonDocument;
  const [source, setSource] = useState(read ? "docx" : "text"), [file, setFile] = useState<File>(), [text, setText] = useState(""), [author, setAuthor] = useState("文档比较");
  const pending = useRef<AbortController | undefined>(undefined);
  const cancel = (): void => { pending.current?.abort(); pending.current = undefined; };
  const submit = async (): Promise<void> => {
    cancel();
    const controller = new AbortController(); pending.current = controller;
    const session = r.editor.session, vector = session.getVersionVector(), epoch = r.epoch;
    let revised = text;
    if (source === "docx") {
      if (!file || !read) throw new DocumentError("InvalidOperation", "请选择要比较的修订版 DOCX 文件。");
      if (file.size > 64 * 1024 * 1024) throw new DocumentError("ResourceLimitExceeded", "修订版 DOCX 超过 64 MiB。");
      revised = await read(file, controller.signal);
    }
    if (controller.signal.aborted || r.disposed || r.epoch !== epoch || r.dialog !== "compare-documents" || r.config.busy || r.state.composing || !r.editor.editable || (source === "docx" && r.config.onReadComparisonDocument !== read))
      throw new DocumentError("OperationCancelled", "文档比较的上下文已改变。");
    if (typeof revised !== "string") throw new DocumentError("InvalidOperation", "宿主未返回有效的比较正文。");
    await session.compareText(revised, { author: author.trim() || "文档比较", expectedVersionVector: vector,
      ...(source === "docx" && file ? { title: (r.config.title ?? "当前文档") + " vs " + file.name } : {}) });
  };
  return <WordDialogFrame runtime={r} slot="compare-documents" title="比较文档" onSubmit={submit} onCleanup={cancel}>
    <label>原文档（当前打开）<input readOnly aria-label="原文档（当前打开）" value={r.config.title ?? "当前文档"}/></label>
    {read && <WordField label="比较来源" value={source} onChange={setSource}><option value="docx">修订版 DOCX 文件</option><option value="text">修订后的文本</option></WordField>}
    {source === "docx" ? <label>修订版 DOCX 文件<input type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" aria-label="修订版 DOCX 文件" onChange={event => setFile(event.currentTarget.files?.[0])}/></label>
      : <label>修订后的文本<textarea aria-label="修订后的文本" value={text} onChange={event => setText(event.currentTarget.value)} rows={12}/></label>}
    <WordField label="修订作者" value={author} onChange={setAuthor}/>
  </WordDialogFrame>;
}
