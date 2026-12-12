import { presentationDefinitionVersion, SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS } from "@doffi/core";
import type { KernelValue, PresentationStyles } from "@doffi/core";

export type PresentationDefinitionKind = "theme" | "layout" | "master" | "notes-master" | "background" | "size";
export interface PresentationDefinitionScope {
  readonly target: string;
  readonly versions: Readonly<Record<string, string | null>>;
}

/** Only catalogue identities and causal versions leave the host. Reading a
 * master or its theme does not materialize the slides which inherit it. */
export function presentationDefinition(styles: PresentationStyles, kind: string, id: string): {
  readonly value: KernelValue;
  readonly scope: PresentationDefinitionScope;
} | undefined {
  const model = styles.presentation.metadata.presentation;
  const target = kind === "size" ? kind : kind + ":" + id;
  const versions: Record<string, string | null> = Object.create(null);
  function observe(key: string): void {
    versions[key] = presentationDefinitionVersion(styles,key);
  }
  function theme(key: string) {
    observe("theme:" + key);
    const item = model.themes.find(t => t.themeId === key);
    if (!item) return;
    const css = new SourceStyleResolver([styles.themeCss],DEFAULT_DOCUMENT_READ_LIMITS).get({tag:"section",attrs:{class:item.cssClass},parent:undefined});
    const properties = Object.fromEntries(Object.entries(css).filter(([name])=>/^--office-(?:theme|palette|major|minor)-/.test(name)));
    return {...item,properties};
  }
  function master(key: string) {
    observe("master:" + key);
    const master = model.masters.find(t => t.masterId === key);
    return master && {master,theme:theme(master.themeId)};
  }
  observe(target);
  let value: unknown;
  switch (kind) {
    case "size": if (id === "*") value = model.size; break;
    case "theme": value = theme(id); break;
    case "master": value = master(id); break;
    case "layout": {
      const layout = model.layouts.find(t => t.layoutId === id);
      if (layout) value = {layout,...master(layout.masterId)};
      break;
    }
    case "notes-master": {
      const notesMaster = model.notesMasters.find(t => t.notesMasterId === id);
      if (notesMaster) value = {notesMaster,theme:theme(notesMaster.themeId)};
      break;
    }
    case "background": {
      if (id === "*" || styles.presentation.slides.some(slide => slide.chunkId === id && !slide.deleted))
        value = styles.backgrounds?.get(id) ?? styles.backgrounds?.get("*") ?? null;
      break;
    }
    default: return;
  }
  return value === undefined ? undefined : {value:value as KernelValue,scope:{target,versions}};
}
