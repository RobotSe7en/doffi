import type { WordStyles, WordMetadata } from "@doffi/core";
type NoteEntry = { reference:NonNullable<WordMetadata["noteReferences"]>[number]; chunkId:string; sectionIndex:number; order:number };
type Directory = {readonly ordinals:ReadonlyMap<string,number>;readonly endnotes:ReadonlyMap<string,NoteEntry>};
const cache=new WeakMap<WordStyles,Directory>();

/** One sparse pass per source. Never read preceding paragraphs for continuous
 * numbering or visit pages to discover endnotes when jumping to the end. */
export function noteDirectory(styles:WordStyles):Directory|undefined {
  const refs=styles.word.noteTargets;
  if(!refs)return undefined;
  const known=cache.get(styles);if(known)return known;
  const metadata=styles.word.metadata,word=metadata.word;
  const sections=new Map(styles.word.chunks.map(d=>[d.chunkId,d.sectionIndex]));
  const definitions=new Map(word?.notes?.map(note=>[note.noteId,note]));
  const ordinals=new Map<string,number>(),endnotes=new Map<string,NoteEntry>();
  const prior=new Map<string,{sectionIndex:number;number:number}>();
  for(const [order,{chunkId,...reference}] of refs.entries()){
    const note=definitions.get(reference.noteId),sectionIndex=sections.get(chunkId);
    if(!note||sectionIndex===undefined)continue;
    const key=note.kind==="footnote"?"footnoteOptions":"endnoteOptions";
    const options:NonNullable<WordMetadata['footnoteOptions']>={...word?.[key],...metadata.sections[sectionIndex]?.[key]};
    const last=prior.get(note.kind);
    const number=!last||options.restart==="eachSect"&&last.sectionIndex!==sectionIndex ? options.start??1:last.number+1;
    prior.set(note.kind,{sectionIndex,number});
    if(options.restart!=="eachPage")ordinals.set(reference.noteId,number);
    if(note.kind==="endnote")endnotes.set(reference.nodeId,{chunkId,sectionIndex,reference,order});
  }
  cache.set(styles,{ordinals,endnotes});
  return {ordinals,endnotes};
}
