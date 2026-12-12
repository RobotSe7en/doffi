import { DocumentError } from "../errors.js";
import { z } from "zod";
import { WordMetadataSchema } from "../contracts/word.js";
import type { WordMetadata } from "../contracts/word.js";
import { DocumentSectionSchema } from "../contracts/word-page.js";
import type { DocumentSection } from "../contracts/word-page.js";
import type { WordChunkView, WordRecord, WordStyles, WordSourceNode } from "./types.js";
import { setWordStyles } from "./storage.js";

export const wordDocumentOptionKeys = ["pageBackground", "protection", "theme", "properties", "bibliography", "template", "buildingBlocks", "trackChanges", "trackingAuthor", "mirrorMargins", "evenAndOddHeaders", "automaticHyphenation", "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter"] as const;
export type WordDocumentOptions = Partial<Pick<WordMetadata, typeof wordDocumentOptionKeys[number]>> & { readonly title?: string };
const schema = WordMetadataSchema.pick({ pageBackground:true, protection:true, theme:true, properties:true, bibliography:true, template:true, buildingBlocks:true, trackChanges:true, trackingAuthor:true, mirrorMargins:true, evenAndOddHeaders:true, automaticHyphenation:true, bordersDoNotSurroundHeader:true, bordersDoNotSurroundFooter:true }).extend({title:z.string().max(1024).optional()});
export function validateWordDocumentOptions(value: WordDocumentOptions): WordDocumentOptions {
  const result = schema.parse(value);
  if (result.template?.target && !/^(?:https?:\/\/[^\s]+|[A-Za-z0-9_][A-Za-z0-9_. -]*\.dotx?)$/i.test(result.template.target)) throw new DocumentError("InvalidOperation","Unsafe document template target.");
  const clean=(value:unknown):unknown=>Array.isArray(value)?value.map(clean):value&&typeof value==="object"?Object.fromEntries(Object.entries(value).filter(([,child])=>child!==undefined).map(([key,child])=>[key,clean(child)])):value;
  return clean(result) as WordDocumentOptions;
}
export const wordParityRecord = (record: WordRecord): boolean => ["documentOptions", "sectionProperties", "storyDefinitions", "storyRemovals"].includes(record.field);
const touched = new WeakSet<WordStyles>();
/** The settings and story shell are derived from current Kernel registers. */
export function overlayWordParity(base: WordStyles, current: WordStyles, views: readonly WordChunkView[]): WordStyles {
  const records = views.flatMap(view => view.records.filter(wordParityRecord));
  if (!records.length && !touched.has(base)) return current;
  touched.add(base);
  const original = base.word.metadata.word; if (!original) return current;
  const options = Object.fromEntries(wordDocumentOptionKeys.flatMap(key => original[key] === undefined ? [] : [[key, original[key]]])) as Record<string, unknown>;
  const sections = base.word.metadata.sections.map(section => ({...section})) as DocumentSection[];
  let title = base.word.metadata.title;
  let shell: WordSourceNode = base.word.shell;
  const removedStories=new Set(records.filter(record=>record.field==="storyRemovals").map(record=>String((record.value as unknown as {storyId:string}).storyId)));
  const removedRoots=new Set(original.stories.filter(story=>removedStories.has(story.storyId)).map(story=>story.rootNodeId));
  const strip=(node:WordSourceNode):WordSourceNode=>node.kind!=="element"?node:{...node,children:node.children.filter(child=>child.kind==="element"?!removedRoots.has(child.attributes["data-node-id"]??""):child.kind!=="chunks"||!removedRoots.has(child.nodeId??"")).map(strip)};
  if(removedRoots.size)shell=strip(shell);
  const stories = original.stories.filter(story=>!removedStories.has(story.storyId));
  const descriptors = current.word.chunks.map(chunk => ({...chunk, storyIds:[...(base.word.chunks.find(item=>item.chunkId===chunk.chunkId)?.storyIds ?? chunk.storyIds)].filter(id=>!removedStories.has(id))}));
  for (const record of records) {
    const value = record.value as unknown as Record<string, unknown>;
    if (record.field === "documentOptions") {
      const key = String(value.key); const parsed = validateWordDocumentOptions({[key]:value.value} as WordDocumentOptions);
      if (key === "title") title = parsed.title!; else options[key] = (parsed as Record<string,unknown>)[key];
    } else if (record.field === "sectionProperties") {
      const index = sections.findIndex(section => section.sectionId === value.sectionId);
      if (index < 0) throw new Error("Unknown Word section record.");
      sections[index] = DocumentSectionSchema.parse({...sections[index], [String(value.key)]:value.value});
    } else if (record.field === "storyDefinitions") {
      const story = value.story as WordMetadata["stories"][number], chunkId = String(value.chunkId), descriptor = descriptors.find(chunk=>chunk.chunkId===chunkId);
      if(story && removedStories.has(story.storyId))continue;
      if (!story || !descriptor || !["header","footer","textBox"].includes(story.kind)) throw new Error("Invalid Word story record.");
      const existing = stories.findIndex(item=>item.storyId===story.storyId); if (existing < 0) stories.push(story); else stories[existing] = story;
      if (!descriptor.storyIds.includes(story.storyId)) descriptor.storyIds.push(story.storyId);
      const source = value.source as WordSourceNode;
      if (shell.kind !== "element") throw new Error("A Word story requires a source shell.");
      const append = (node: WordSourceNode): WordSourceNode => node.kind !== "element" ? node : node.tagName === "article" && node.attributes["data-office-kind"] === "document" ? {...node, children:[...node.children.filter(item=>item.kind==="element" ? item.attributes["data-node-id"]!==story.rootNodeId : item.kind!=="chunks" || item.nodeId!==story.rootNodeId),source]} : {...node,children:node.children.map(append)};
      shell = append(shell);
    }
  }
  const word = {...current.word.metadata.word} as WordMetadata;
  for (const key of wordDocumentOptionKeys) { delete (word as unknown as Record<string,unknown>)[key]; if (options[key] !== undefined) (word as unknown as Record<string,unknown>)[key] = options[key]; }
  word.stories = stories;
  if(original.nativeContent&&word.nativeContent){const themeChanged=records.some(record=>record.field==="documentOptions"&&(record.value as unknown as {key:string}).key==="theme");word.nativeContent={...word.nativeContent,relationships:original.nativeContent.relationships.filter(relation=>!themeChanged||!relation.root||!relation.type.endsWith("/theme"))};}
  const metadata = {...current.word.metadata,sections,word};
  // Optional source metadata stays absent. An own undefined value is invalid
  // Kernel data even though JSON.stringify would silently omit that property.
  if (title === undefined) delete metadata.title;
  else metadata.title = title;
  let themeCss=current.themeCss;
  const themeChanged=records.some(record=>record.field==="documentOptions"&&(record.value as unknown as {key:string}).key==="theme");
  if(themeChanged){
    themeCss=themeCss.replace(/\n?\/\*doffi-word-parity-theme\*\/[\s\S]*?\/\*doffi-word-parity-theme:end\*\//g,"");
    const values:Record<string,string>={};
    for(const[role,color]of Object.entries(word.theme?.colors??{}))if(color)values["--office-theme-"+role]="#"+color;
    for(const[alias,role]of Object.entries({tx1:"dk1",bg1:"lt1",tx2:"dk2",bg2:"lt2"}))if(values["--office-theme-"+role])values["--office-theme-"+alias]=values["--office-theme-"+role]!;
    const fonts:Record<string,string>={};
    if(word.theme?.minorLatin){fonts["--word-font-ascii"]=JSON.stringify(word.theme.minorLatin);fonts["--word-font-hAnsi"]=JSON.stringify(word.theme.minorLatin);fonts["font-family"]="var(--word-font-ascii,var(--word-font-hAnsi,inherit))";}
    if(word.theme?.minorEastAsia)fonts["--word-font-eastAsia"]=JSON.stringify(word.theme.minorEastAsia);
    const rule=(selector:string,properties:Record<string,string>):string=>Object.keys(properties).length?selector+"{"+Object.entries(properties).map(([key,value])=>key+":"+value+"!important").join(";")+"}":"";
    themeCss+='\n/*doffi-word-parity-theme*/\n'+rule(':root,[data-office-kind="document"]',values)+rule('[data-office-kind="document"],[data-office-story="main"]',fonts)+'\n/*doffi-word-parity-theme:end*/';
  }

  const same = (a:unknown,b:unknown):boolean => a===b || JSON.stringify(a)===JSON.stringify(b);
  if (current.themeCss===themeCss && same(current.word.metadata.sections,sections) && current.word.metadata.title===title && wordDocumentOptionKeys.every(key=>same(current.word.metadata.word?.[key],word[key])) && same(current.word.metadata.word?.stories,stories) && same(current.word.metadata.word?.nativeContent,word.nativeContent) && same(current.word.chunks,descriptors) && same(current.word.shell,shell)) return current;
  return setWordStyles(current.tokens,themeCss,{...current.word,metadata,shell,chunks:descriptors});
}

/** Theme fonts update the same source style definitions used by all surfaces. */
export function wordThemeStyleInputs(styles:WordStyles,theme:NonNullable<WordMetadata["theme"]>):readonly import("./word-session.js").WordStyleInput[]{
 const fonts=(latin:string|undefined,eastAsia:string|undefined):Record<string,string>=>({...latin?{"font-family":JSON.stringify(latin),"--word-font-ascii":JSON.stringify(latin),"--word-font-hAnsi":JSON.stringify(latin)}:{},...eastAsia?{"--word-font-eastAsia":JSON.stringify(eastAsia)}:{}}),inputs:import("./word-session.js").WordStyleInput[]=[];
 for(const style of styles.word.metadata.word?.styles??[]){if(style.kind!=="paragraph")continue;const heading=/^(?:Heading[1-9]|Title|Subtitle)$/.test(style.styleId),normal=style.default||style.styleId==="Normal",font=heading?fonts(theme.majorLatin,theme.majorEastAsia):normal?fonts(theme.minorLatin,theme.minorEastAsia):{};if(Object.keys(font).length)inputs.push({styleId:style.styleId,kind:"paragraph",font});}
 return inputs;
}
