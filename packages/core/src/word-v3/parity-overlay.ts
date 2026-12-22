import { sectionRuns } from "./section-runs.js";
import { DocumentError } from "../errors.js";
import { z } from "zod";
import { WordMetadataSchema } from "../contracts/word.js";
import type { WordMetadata } from "../contracts/word.js";
import { DocumentSectionSchema } from "../contracts/word-page.js";
import type { DocumentSection } from "../contracts/word-page.js";
import type { WordRecord, WordStyles, WordSourceNode, WordSharedData } from "./types.js";
import { setWordStyles } from "./storage.js";

export const wordDocumentOptionKeys = ["footnoteOptions","endnoteOptions","pageBackground", "protection", "theme", "properties", "bibliography", "template", "buildingBlocks", "trackChanges", "trackingAuthor", "mirrorMargins", "evenAndOddHeaders", "automaticHyphenation", "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter"] as const;
export type WordDocumentOptions = Partial<Pick<WordMetadata, typeof wordDocumentOptionKeys[number]>> & { readonly title?: string };
const schema = WordMetadataSchema.pick({ footnoteOptions:true,endnoteOptions:true, pageBackground:true, protection:true, theme:true, properties:true, bibliography:true, template:true, buildingBlocks:true, trackChanges:true, trackingAuthor:true, mirrorMargins:true, evenAndOddHeaders:true, automaticHyphenation:true, bordersDoNotSurroundHeader:true, bordersDoNotSurroundFooter:true }).extend({title:z.string().max(1024).optional()});
export function validateWordDocumentOptions(value: WordDocumentOptions): WordDocumentOptions {
  const result = schema.parse(value);
  if (result.template?.target && !/^(?:https?:\/\/[^\s]+|[A-Za-z0-9_][A-Za-z0-9_. -]*\.dotx?)$/i.test(result.template.target)) throw new DocumentError("InvalidOperation","Unsafe document template target.");
  const clean=(value:unknown):unknown=>Array.isArray(value)?value.map(clean):value&&typeof value==="object"?Object.fromEntries(Object.entries(value).filter(([,child])=>child!==undefined).map(([key,child])=>[key,clean(child)])):value;
  return clean(result) as WordDocumentOptions;
}
export const wordParityRecord = (record: WordRecord): boolean => ["documentOptions", "sectionStarts", "sectionProperties", "storyDefinitions", "storyRemovals"].includes(record.field);
export function equalDefinition(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (!a || !b || typeof a !== "object" || typeof b !== "object" || Array.isArray(a) !== Array.isArray(b)) return false;
  const keys = Object.keys(a);
  return keys.length === Object.keys(b).length && keys.every(key => Object.hasOwn(b, key) &&
    equalDefinition((a as Record<string, unknown>)[key], (b as Record<string, unknown>)[key]));
}

/** The settings and story shell are derived from current Kernel registers. */
export function overlayWordParity(base: WordStyles, current: WordStyles, records: readonly WordRecord[],
  original: NonNullable<WordSharedData["metadata"]["word"]>, themeSource: WordSharedData["themeSource"]): WordStyles {
  if (!records.length && !base.word.themeSource && current.word.metadata.word === original) return current;
  const options = Object.fromEntries(wordDocumentOptionKeys.flatMap(key => original[key] === undefined ? [] : [[key, original[key]]])) as Record<string, unknown>;
  const runs = sectionRuns(base.word, records);
  const sections = runs?.sections ?? [...base.word.metadata.sections] as DocumentSection[];
  let title = base.word.metadata.title;
  let shell: WordSourceNode = base.word.shell;
  const removedStories=new Set(records.filter(record=>record.field==="storyRemovals").map(record=>String((record.value as unknown as {storyId:string}).storyId)));
  const removedRoots=new Set(original.stories.filter(story=>removedStories.has(story.storyId)).map(story=>story.rootNodeId));
  const strip=(node:WordSourceNode):WordSourceNode=>node.kind!=="element"?node:{...node,children:node.children.filter(child=>child.kind==="element"?!removedRoots.has(child.attributes["data-node-id"]??""):child.kind!=="chunks"||!removedRoots.has(child.nodeId??"")).map(strip)};
  if(removedRoots.size)shell=strip(shell);
  const notes = new Map((original.notes??[]).filter(note=>!removedStories.has(note.storyId)).map(note=>[note.storyId,note]));
  const stories = original.stories.filter(story=>!removedStories.has(story.storyId));
  // Descriptors are ordered by the fixed package chunk index. Only story
  // membership is derived here. Keep live numbering and table hints intact.
  const storyIds = new Map<string, string[]>();
  for (const chunk of base.word.chunks) if (chunk.storyIds.length)
    storyIds.set(chunk.chunkId, chunk.storyIds.filter(id => !removedStories.has(id)));
  for (const record of records) {
    const value = record.value as unknown as Record<string, unknown>;
    if (record.field === "documentOptions") {
      const key = String(value.key); const parsed = validateWordDocumentOptions({[key]:value.value} as WordDocumentOptions);
      if (key === "title") title = parsed.title!; else options[key] = (parsed as Record<string,unknown>)[key];
    } else if (record.field === "sectionProperties") {
      const index = sections.findIndex(section => section.sectionId === value.sectionId);
      if (index < 0 && records.some(item => item.field === "sectionStarts" && (item.value as { sectionId?: string }).sectionId === value.sectionId)) continue;
      if (index < 0) throw new Error("Unknown Word section record.");
      if(value.key==="pageNumberStart" && value.value===null) {
        const {pageNumberStart: _old, ...currentSection} = sections[index]!;
        sections[index] = currentSection;
      } else sections[index] = DocumentSectionSchema.parse({...sections[index], [String(value.key)]:value.value});
    } else if (record.field === "storyDefinitions") {
      const story = value.story as WordMetadata["stories"][number], chunkId = String(value.chunkId), descriptor = base.word.chunks.find(chunk=>chunk.chunkId===chunkId);
      if(story && removedStories.has(story.storyId))continue;
      if (!story || !descriptor || !["header","footer","textBox","footnote","endnote"].includes(story.kind)) throw new Error("Invalid Word story record.");
      if (value.note) {
        const note = WordMetadataSchema.shape.notes.unwrap().element.parse(value.note);
        if (note.kind!==story.kind||note.storyId!==story.storyId) throw new DocumentError("InvalidOperation","脚注或尾注与故事不匹配。");
        notes.set(note.storyId,note);
      }
      const existing = stories.findIndex(item=>item.storyId===story.storyId); if (existing < 0) stories.push(story); else stories[existing] = story;
      const ids = storyIds.get(chunkId) ?? [];
      if (!ids.includes(story.storyId)) ids.push(story.storyId);
      storyIds.set(chunkId, ids);
      const source = value.source as WordSourceNode;
      if (shell.kind !== "element") throw new Error("A Word story requires a source shell.");
      const append = (node: WordSourceNode): WordSourceNode => node.kind !== "element" ? node : node.tagName === "article" && node.attributes["data-office-kind"] === "document" ? {...node, children:[...node.children.filter(item=>item.kind==="element" ? item.attributes["data-node-id"]!==story.rootNodeId : item.kind!=="chunks" || item.nodeId!==story.rootNodeId),source]} : {...node,children:node.children.map(append)};
      shell = append(shell);
    }
  }
  let descriptors = current.word.chunks;
  for (const [index, chunk] of current.word.chunks.entries()) {
    const ids = storyIds.get(chunk.chunkId) ?? [];
    const sectionIndex = runs?.indexes.get(chunk.chunkId) ?? base.word.chunks[index]?.sectionIndex;
    if (equalDefinition(chunk.storyIds, ids) && chunk.sectionIndex === sectionIndex) continue;
    if (descriptors === current.word.chunks) descriptors = [...descriptors];
    (descriptors as typeof chunk[])[index] = { ...chunk, storyIds: ids, ...(sectionIndex === undefined ? {} : { sectionIndex }) };
  }
  const word = {...current.word.metadata.word} as WordMetadata;
  for (const key of wordDocumentOptionKeys) { delete (word as unknown as Record<string,unknown>)[key]; if (options[key] !== undefined) (word as unknown as Record<string,unknown>)[key] = options[key]; }
  word.stories = stories;
  if (notes.size || original.notes) word.notes = [...notes.values()];
  else delete word.notes;
  const themeChanged = records.some(record => record.field === "documentOptions" && (record.value as {key:string}).key === "theme");
  if (original.nativeContent && word.nativeContent) word.nativeContent = { ...word.nativeContent,
    relationships: original.nativeContent.relationships.filter(relation => !themeChanged || !relation.root || !relation.type.endsWith("/theme")) };
  const prior = current.word.metadata.word;
  if (prior) {
    for (const key of [...wordDocumentOptionKeys, "stories", "notes", "nativeContent"] as const)
      if (word[key] !== undefined && equalDefinition(prior[key], word[key]))
        (word as unknown as Record<string,unknown>)[key] = prior[key];
  }
  // Keep referential identity for untouched sections so a header change in
  // one section cannot trigger a geometry reset in every following section.
  for (const [index, section] of sections.entries()) {
    const priorSection = current.word.metadata.sections[index];
    if (priorSection && equalDefinition(priorSection, section)) sections[index] = priorSection as DocumentSection;
  }
  const metadata = { ...current.word.metadata, sections: equalDefinition(current.word.metadata.sections, sections)
    ? current.word.metadata.sections : sections, word };
  // Optional source metadata stays absent. An own undefined value is invalid
  // Kernel data even though JSON.stringify would silently omit that property.
  if (title === undefined) delete metadata.title;
  else metadata.title = title;
  let themeCss=current.themeCss;
  if(themeChanged){
    const values:Record<string,string>={};
    for(const[role,color]of Object.entries(word.theme?.colors??{}))if(color)values["--office-theme-"+role]="#"+color;
    for(const[alias,role]of Object.entries({tx1:"dk1",bg1:"lt1",tx2:"dk2",bg2:"lt2"}))if(values["--office-theme-"+role])values["--office-theme-"+alias]=values["--office-theme-"+role]!;
    const fonts:Record<string,string>={};
    if(word.theme?.minorLatin){fonts["--word-font-ascii"]=JSON.stringify(word.theme.minorLatin);fonts["--word-font-hAnsi"]=JSON.stringify(word.theme.minorLatin);fonts["font-family"]="var(--word-font-ascii,var(--word-font-hAnsi,inherit))";}
    if(word.theme?.minorEastAsia)fonts["--word-font-eastAsia"]=JSON.stringify(word.theme.minorEastAsia);
    const rule=(selector:string,properties:Record<string,string>):string=>Object.keys(properties).length?selector+"{"+Object.entries(properties).map(([key,value])=>key+":"+value+"!important").join(";")+"}":"";
    themeCss+='\n/*doffi-word-parity-theme*/\n'+rule(':root,[data-office-kind="document"]',values)+rule('[data-office-kind="document"],[data-office-story="main"]',fonts)+'\n/*doffi-word-parity-theme:end*/';
  }

  if (current.themeCss === themeCss && current.word.metadata.sections === metadata.sections &&
    current.word.metadata.title === metadata.title && equalDefinition(prior, word) &&
    current.word.chunks === descriptors && equalDefinition(current.word.shell, shell) &&
    equalDefinition(current.word.themeSource, themeSource)) return current;
  const next = { ...current.word, metadata, shell, chunks: descriptors };
  if (runs) next.sectionStarts = runs.starts;
  else delete next.sectionStarts;
  if (themeSource) next.themeSource = themeSource;
  else delete next.themeSource;
  return setWordStyles(current.tokens, themeCss, next);
}

/** Theme fonts update the same source style definitions used by all surfaces. */
export function wordThemeStyleInputs(styles:WordStyles,theme:NonNullable<WordMetadata["theme"]>):readonly import("./word-session.js").WordStyleInput[]{
 const fonts=(latin:string|undefined,eastAsia:string|undefined):Record<string,string>=>({...latin?{"font-family":JSON.stringify(latin),"--word-font-ascii":JSON.stringify(latin),"--word-font-hAnsi":JSON.stringify(latin)}:{},...eastAsia?{"--word-font-eastAsia":JSON.stringify(eastAsia)}:{}}),inputs:import("./word-session.js").WordStyleInput[]=[];
 for(const style of styles.word.metadata.word?.styles??[]){if(style.kind!=="paragraph")continue;const heading=/^(?:Heading[1-9]|Title|Subtitle)$/.test(style.styleId),normal=style.default||style.styleId==="Normal",font=heading?fonts(theme.majorLatin,theme.majorEastAsia):normal?fonts(theme.minorLatin,theme.minorEastAsia):{};if(Object.keys(font).length)inputs.push({styleId:style.styleId,kind:"paragraph",font});}
 return inputs;
}
