import { InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { createWordDocumentSource, createWordChunkPlan, openDocument } from "@doffi/core/internal";
import type { WordDocumentMetadata } from "@doffi/core";
import type { WordChunkPlan } from "@doffi/core/internal";
import { createWordV3Browser, wordStoreData } from "./word-browser-harness.mjs";

const enc = new TextEncoder(),
  dec = new TextDecoder();
export function plan(html: string, capacity = 20, columns = 1, shortPage = false): WordChunkPlan {
  const files = new Map(createWordDocumentSource({ documentId: "v3-browser" }));
  files.set(
    "content.html",
    enc.encode(
      dec.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, html),
    ),
  );
  if (columns > 1 || shortPage) {
    const metadata = JSON.parse(dec.decode(files.get("metadata.json")!)) as WordDocumentMetadata;
    if (columns > 1) metadata.sections[0]!.columns = { count: columns, gap: 12 };
    metadata.pageSetup = {
      unit: "pt",
      width: 300,
      height: 120,
      margins: { top: 12, right: 12, bottom: 12, left: 12 },
    };
    files.set("metadata.json", enc.encode(JSON.stringify(metadata)));
  }
  return createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: capacity });
}
export async function store(p: WordChunkPlan): Promise<InMemoryChunkStore> {
  const s = new InMemoryChunkStore(p.manifest);
  await s.writeStyles(p.styles.tokens, p.styles.themeCss);
  for (const snapshot of p.snapshots)
    await s.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  return s;
}

type Harness = Awaited<ReturnType<typeof createWordV3Browser>>;
export async function measureTable(harness: Harness) {
  const rows = Array.from(
    { length: 520 },
    (_, i) =>
      `<tr data-node-id="row${i}"${i === 0 ? ' data-word-tbl-header="true"' : ""}><td data-node-id="cell${i}"><p class="word-normal" data-node-id="p${i}">行 ${i}</p></td></tr>`,
  ).join("");
  const source = await store(
    plan(
      `<table data-node-id="large" style="width:400pt;border-collapse:collapse"><tbody>${rows}</tbody></table>`,
    ),
  );
  await harness.page.evaluate(
    async (data) => {
      const w = window as unknown as { wordV3Store(data: unknown): Promise<unknown>; testStore: unknown };
      w.testStore = await w.wordV3Store(data);
    },
    await wordStoreData(source),
  );
  const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const {createWordKernelSession,mountVirtualizedWordCanvas}=window.wordV3;
      const session=createWordKernelSession({actorId:'table',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();
      let units=0;const measureStart=performance.now(),canvas=mountVirtualizedWordCanvas(document.getElementById('host'),session,{fonts:window.wordV3Fonts,background:false,onUnitStart:()=>units++});await canvas.ready;
      let peakRows=0;const observer=new MutationObserver(()=>{peakRows=Math.max(peakRows,canvas.stage.querySelectorAll('tr').length+canvas.measurePool.element.querySelectorAll('tr').length)});observer.observe(canvas.element.shadowRoot,{childList:true,subtree:true});
      await canvas.measureAll();const measureMs=performance.now()-measureStart;await canvas.jumpToPage(canvas.layout.pageCount()-1);await canvas.syncViewport();
      const result={measureMs,units,pages:canvas.layout.pageCount(),rows:canvas.stage.querySelectorAll('tr').length,peakRows,headers:canvas.stage.querySelectorAll('thead,[data-word-tbl-header]').length,placeholders:canvas.stage.querySelectorAll('[data-word-row-placeholder]').length,last:Boolean(canvas.stage.querySelector('[data-node-id="row519"]'))};observer.disconnect();canvas.dispose();await session.dispose();return result;
    })()`);
  return result;
}
