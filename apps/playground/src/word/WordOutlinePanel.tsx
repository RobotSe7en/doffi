import type { WordV3OutlineItem } from "@doffi/editor";

export function WordOutlinePanel({ items, onNavigate, onClose }: {
  readonly items: readonly WordV3OutlineItem[];
  readonly onNavigate: (item: WordV3OutlineItem) => void;
  readonly onClose: () => void;
}) {
  return <aside className="word-wb-outline" aria-label="文档大纲">
    <div className="word-wb-panel-title"><h2>文档大纲</h2><button type="button" aria-label="收起大纲" onClick={onClose}>‹</button></div>
    <p className="word-wb-muted">{items.length} 个标题</p>
    {items.length ? <nav aria-label="标题导航"><ol>{items.map(item => <li key={item.chunkId + ":" + item.nodeId} className={"word-wb-outline-level-" + Math.min(6, Math.max(1, item.level))}>
      <button type="button" title={item.title} onClick={() => onNavigate(item)}><span>{item.title || "未命名标题"}</span>{!item.loaded && <small>按需打开</small>}</button>
    </li>)}</ol></nav> : <p className="word-wb-empty">应用标题样式后，这里会显示文档大纲。</p>}
  </aside>;
}
