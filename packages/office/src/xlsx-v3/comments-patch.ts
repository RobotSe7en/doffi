import { nativeXmlParser } from "./native-xml.js";
import { VML, VML_EXCEL } from "../xlsx/vml-notes.js";
import { createOpaqueId, DocumentError, workbookCommentThreads } from "@doffi/core";
import type { WorkbookV3CommentThread as Thread, WorkbookV3SharedData, DocumentReadLimits } from "@doffi/core";
import { openOpcFiles } from "../ooxml/package.js";
import { relativePart, relationshipPartPath } from "../ooxml/opc-paths.js";
import { attr, child, elements, text, S, PKG, R, xml } from "../ooxml/xml.js";
import type { XmlNode } from "../ooxml/xml.js";
import { serializeXml } from "../ooxml/serialize.js";
import { encodeUtf8, decodeUtf8 } from "../ooxml/codecs.js";
import { escapeXml, escapeXmlAttr as esc } from "../ooxml/xml-escape.js";
import { THREADED_COMMENTS as TC } from "../xlsx/threaded-comments.js";
import type { NativeThreads } from "../xlsx/threaded-comments.js";
import { COMMENT_REVISION as XR } from "../xlsx/comment-attributes.js";
import type { NativeClassicNotes } from "../xlsx/classic-comments.js";
import type { WorkbookCommentRecords } from "../xlsx/comment-mapping.js";
import { spreadsheetStringText } from "../xlsx/strings.js";
import { address, xstring, stringText } from "../xlsx-export/xml.js";

const CT="http://schemas.openxmlformats.org/package/2006/content-types";
const MS="http://schemas.microsoft.com/office/2017/10/relationships";
const declaration='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const fail=(message:string):never=>{throw new DocumentError("InvalidDocument",message);};

/** Retain editable bodies, including cached modern replies, without storing an HTML page. */
export function nativeCommentThreads(notes:NativeClassicNotes, native:NativeThreads, records:WorkbookCommentRecords):Map<string,Thread[]> {
    const bySheet=new Map<string,Thread[]>(), authors=new Map(records.authors.map(a=>[a.authorId,a]));
    const classic=new Map(notes.notes.map(n=>[n.sheetId+":"+n.cell.row+":"+n.cell.column,n]));
    const threads=new Map(native.threads.map(t=>[t.root.id,t]));
    const people=new Map(native.people.map(p=>[p.id,p.name]));
    const modern=(m:NativeThreads["threads"][number]["root"])=>({id:m.id,author:people.get(m.personId)!,personId:m.personId,text:m.text,
        ...(m.date ? {date:m.date}:{}),...(m.parentId ? {parentId:m.parentId}:{}),...(m.resolved?{resolved:true}:{})});
    for (const annotation of records.annotations) {
        if (annotation.anchor.kind!=="cells") continue;
        const {sheetId,ranges}=annotation.anchor, range=ranges[0] as Thread["range"], id=annotation.annotationId;
        const thread=threads.get(annotation.sourceId ?? "");
        const common={id,version:id,status:annotation.status==="closed" ? "resolved" as const : annotation.status,...(range?{range,original:range.from}:{}),
            ...(annotation.status==="needs_reanchor"?{previousStatus:thread?.root.resolved?"resolved" as const:"open" as const}:{})};
        const items=bySheet.get(sheetId) ?? [];
        if (thread) items.push({...common,format:"modern",root:modern(thread.root),replies:thread.replies.map(modern)});
        else if (range) {
            const note=classic.get(sheetId+":"+range.from.row+":"+range.from.column)!;
            const node=child(note.source,"text",S)!, simple=child(node,"t",S);
            const text=simple?spreadsheetStringText(simple):elements(node,"r",S).map(run=>spreadsheetStringText(child(run,"t",S)!)).join("");
            const uid=note.guid ?? note.uid ?? "{"+createOpaqueId().toUpperCase()+"}";
            items.push({...common,format:"classic",root:{id:uid,author:authors.get(note.authorId)!.name,text},replies:[]});
        }
        bySheet.set(sheetId,items);
    }
    return bySheet;
}
function noteShape(t:Thread,i:number) {
    const {row,column}=t.range!.from, x=Math.min(column+1,16379),y=Math.min(row,1048570);
    return '<v:shape id="_x0000_s'+(1025+i)+'" type="#_x0000_t202" style="position:absolute;width:144pt;height:79pt;z-index:'+(1+i)+';visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>'+[x,10,y,2,x+3,20,y+4,4].join(", ")+'</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>'+row+'</x:Row><x:Column>'+column+'</x:Column></x:ClientData></v:shape>';
}
const vmlStart='<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';
// Keep VML anchors and appearances for existing notes. The structural adapter
// has already moved the shape and its clientData when an axis was edited.
function mergeNoteShapes(old: XmlNode | undefined, threads: readonly Thread[], parse: (xml: string) => XmlNode) {
    if (!old) return vmlStart + threads.map(noteShape).join("") + "</xml>";
    const ids = new Set<string>(), notes = new Map<string, XmlNode>();
    for (const item of elements(old, undefined, VML)) {
        const id = attr(item, "id", "");
        if (id) ids.add(id);
        if (item.name !== "shape") continue;
        const data = child(item, "ClientData", VML_EXCEL);
        const row = data && child(data, "Row", VML_EXCEL), column = data && child(data, "Column", VML_EXCEL);
        if (row && column) notes.set(address({row: Number(text(row)), column: Number(text(column))}), item);
    }
    const root: XmlNode = { ...old, content: old.content.filter(item =>
        typeof item === "string" || item.uri !== VML || item.name !== "shape") };
    let next = 0;
    const used = new Set<XmlNode>();
    for (const t of threads) {
        const at = t.range!.from;
        const prior = t.original && (notes.get(address(at)) ?? notes.get(address(t.original)));
        if (prior && !used.has(prior)) {
            const data = child(prior, "ClientData", VML_EXCEL)!;
            child(data, "Row", VML_EXCEL)!.content.splice(0, Infinity, String(at.row));
            child(data, "Column", VML_EXCEL)!.content.splice(0, Infinity, String(at.column));
            root.content.push(prior);
            used.add(prior);
            continue;
        }
        while (ids.has("_x0000_s" + (1025 + next))) next++;
        const generated = parse(vmlStart + noteShape(t, next++) + "</xml>");
        if (!ids.has("_x0000_t202")) {
            ids.add("_x0000_t202");
            root.content.push(child(generated, "shapetype", VML)!);
        }
        root.content.push(child(generated, "shape", VML)!);
    }
    return serializeXml(root);
}

function threadedXml(t:Thread, source:ReadonlyMap<string,XmlNode>):string {
    return [t.root,...t.replies].map(m=>{
        const old=source.get(m.id.toUpperCase()), mentions=!m.edited && old && child(old,"mentions",TC);
        const done=m===t.root ? t.status==="resolved" : m.resolved;
        return '<threadedComment ref="'+address(t.range!.from)+'" id="'+esc(m.id)+'" personId="'+esc(m.personId!)+'"'+
            (m.date?' dT="'+esc(m.date)+'"':"")+(m.parentId?' parentId="'+esc(m.parentId)+'"':"")+(done?' done="1"':"")+
            '><text>'+escapeXml(xstring(m.text))+'</text>'+(mentions?serializeXml(mentions,undefined,TC):"")+'</threadedComment>';
    }).join("");
}
// MS-XLSX 2.3.7.3. One legacy record per root, never one per reply.
function legacyXml(threads:readonly Thread[],old:ReadonlyMap<string,XmlNode>):string {
    const authors=new Map<string,number>();
    const comments=threads.map(t=>{
        const modern=t.format==="modern", author=modern?"tc="+t.root.id:t.root.author;
        if (!authors.has(author)) authors.set(author,authors.size);
        const ref=address(t.range!.from), original=!modern && t.original ? old.get(ref) ?? old.get(address(t.original)):undefined;
        const rich=!t.root.edited && original && child(original,"text",S);
        const pr=original && child(original,"commentPr",S);
        const legacy=modern?"[Threaded comment]\n\n"+[t.root,...t.replies].map(m=>m.author+"\n    "+m.text).join("\n\n"):t.root.text;
        return '<comment ref="'+ref+'" authorId="'+authors.get(author)+'" xr:uid="'+esc(t.root.id)+'">'+
            (rich?serializeXml(rich,undefined,S):'<text>'+stringText(legacy.slice(0,32767).replace(/[\ud800-\udbff]$/,""))+'</text>')+
            (pr?serializeXml(pr,undefined,S):"")+'</comment>';
    });
    return '<comments xmlns="'+S+'" xmlns:xr="'+XR+'" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr"><authors>'+
        [...authors.keys()].map(author=>'<author>'+escapeXml(xstring(author))+'</author>').join("")+'</authors><commentList>'+comments.join("")+'</commentList></comments>';
}

// The worksheet sequence after legacyDrawing. Extension lists can also
// occur inside cells and rules, where they must remain byte-for-byte intact.
const afterNoteDrawing = new Set(["legacyDrawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"]);
function bindNoteDrawing(source: string, limits: DocumentReadLimits, relationship?: string): string {
    const parser = nativeXmlParser(source, limits);
    let depth = 0, nodes = 0, start = -1, end = -1;
    parser.on("opentag", tag => {
        if (++depth > limits.maxDepth || ++nodes > limits.maxNodes)
            throw new DocumentError("ResourceLimitExceeded", "Worksheet drawing XML exceeds its node budget.");
        if (depth !== 2 || tag.uri !== S || start >= 0) return;
        if (relationship ? afterNoteDrawing.has(tag.local) : tag.local === "legacyDrawing")
            start = source.lastIndexOf("<", parser.position - 1);
    });
    parser.on("closetag", tag => {
        if (depth === 2 && !relationship && tag.uri === S && tag.local === "legacyDrawing")
            end = parser.position;
        if (depth === 1 && relationship && start < 0)
            start = source.lastIndexOf("</", parser.position - 1);
        depth--;
    });
    parser.write(source).close();
    if (start < 0 || (!relationship && end <= start)) return fail("Unable to bind worksheet note drawing.");
    const drawing = relationship ? '<legacyDrawing xmlns="'+S+'" xmlns:r="'+R+'" r:id="'+esc(relationship)+'"/>' : "";
    return source.slice(0, start) + drawing + source.slice(relationship ? start : end);
}

export function patchWorkbookComments(files:Map<string,Uint8Array>,shared:WorkbookV3SharedData,limits:DocumentReadLimits):void {
    const changed=shared.sheets.filter(s=>s.commentsChanged || s.commentThreads?.some(t=>t.format==="modern" && t.status!=="needs_reanchor"));
    if (!changed.length) return;
    const opc=openOpcFiles(files,{limits},{nodes:0}), workbook=shared.nativeWorkbookPart!;
    const parse=(s:string)=>xml(encodeUtf8(s),"comment-patch.xml",limits,{nodes:0});
    const types=opc.read("[Content_Types].xml");
    const save=(path:string,s:string)=>files.set(path,encodeUtf8(declaration+s));
    const people=new Map<string,string>();
    const personPart=opc.related(workbook,"person");
    if (personPart) for (const n of elements(opc.read(personPart),"person",TC)) people.set(attr(n,"id","")!.toUpperCase(),serializeXml(n,undefined,TC));
    function part(owner:string,type:string,path:string,mime:string,needed:boolean) {
        const relPath=relationshipPartPath(owner);
        const rels=files.has(relPath)?xml(files.get(relPath)!,relPath,limits,{nodes:0}):parse('<Relationships xmlns="'+PKG+'"/>');
        const current=[...opc.relationships(owner).values()].find(rel=>rel.type===type && !rel.external);
        if (!needed && !current) return;
        if (current && needed) return {path:current.target,id:current.id};
        if (current) {
            rels.content.splice(0,rels.content.length,...rels.content.filter(n=>typeof n==="string" || attr(n,"Id","")!==current.id));
            types.content.splice(0,types.content.length,...types.content.filter(n=>typeof n==="string" || attr(n,"PartName","")!=="/"+current.target));
            files.delete(current.target);
            if (elements(rels,undefined,PKG).length) save(relPath,serializeXml(rels,undefined,PKG));
            else files.delete(relPath);
            return;
        }
        let next=1;
        const original=path;
        while(files.has(path)) path=original.replace(/(\.[^.]+)$/,"-"+(++next)+"$1");
        const ids=new Set(elements(rels,undefined,PKG).map(n=>attr(n,"Id","")));
        let id="rId1"; for (let i=2;ids.has(id);i++) id="rId"+i;
        rels.content.push(parse('<Relationship xmlns="'+PKG+'" Id="'+id+'" Type="'+type+'" Target="'+esc(relativePart(owner,path))+'"/>'));
        save(relPath,serializeXml(rels,undefined,PKG));
        types.content.push(parse('<Override xmlns="'+CT+'" PartName="/'+esc(path)+'" ContentType="'+mime+'"/>'));
        return {path,id};
    }
    for (const sheet of changed) {
        const threads=workbookCommentThreads(sheet,shared.axisEdits),owner=sheet.nativePart!,index=shared.sheets.indexOf(sheet)+1;
        if (threads.some(t=>!t.range || t.status==="needs_reanchor")) {
            if (sheet.commentsChanged) fail("Reanchor unresolved comments before replacing native comment parts.");
            continue;
        }
        const modern=threads.filter(t=>t.format==="modern");
        const oldLegacy=opc.related(owner,"comments"),oldVml=opc.related(owner,"vmlDrawing");

        const notes=new Map<string,XmlNode>(),messages=new Map<string,XmlNode>();
        if (oldLegacy) for (const node of elements(child(opc.read(oldLegacy),"commentList",S),"comment",S)) notes.set(attr(node,"ref","")!,node);
        if (oldLegacy && oldVml && !sheet.commentsChanged && !shared.axisEdits?.length) {
            const authors = elements(child(opc.read(oldLegacy), "authors", S), "author", S).map(a => text(a).toUpperCase());
            if (modern.every(t => {
                const note = notes.get(address(t.range!.from));
                return note && authors[Number(attr(note, "authorId", ""))] === "TC=" + t.root.id.toUpperCase()
                    && attr(note, "uid", XR)?.toUpperCase() === t.root.id.toUpperCase();
            })) continue;
        }
        const oldThreads=opc.related(owner,"threadedComment");
        if (oldThreads) for (const n of elements(opc.read(oldThreads),"threadedComment",TC)) messages.set(attr(n,"id","")!.toUpperCase(),n);
        const legacy=part(owner,R+"/comments","xl/comments"+index+".xml","application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",!!threads.length);
        const vml=part(owner,R+"/vmlDrawing","xl/drawings/vmlDrawing"+index+".vml","application/vnd.openxmlformats-officedocument.vmlDrawing",!!threads.length);
        const tc=part(owner,MS+"/threadedComment","xl/threadedComments/threadedComment"+index+".xml","application/vnd.ms-excel.threadedcomments+xml",!!modern.length);
        if (tc) {
            for (const t of modern) for (const m of [t.root,...t.replies]) {
                if (!m.personId) return fail("Missing threaded comment author.");
                const personKey = m.personId.toUpperCase();
                if (!people.has(personKey)) people.set(personKey,'<person displayName="'+esc(xstring(m.author))+'" id="'+esc(m.personId)+'" userId="'+esc(m.personId)+'" providerId="None"/>');
            }
            save(tc.path,'<ThreadedComments xmlns="'+TC+'">'+modern.map(t=>threadedXml(t,messages)).join("")+'</ThreadedComments>');
        }
        if (legacy && vml) {
            save(legacy.path,legacyXml(threads,notes));
            files.set(vml.path,encodeUtf8(mergeNoteShapes(oldVml ? opc.read(oldVml) : undefined,threads,parse)));
        }
        if (!!oldVml!==!!vml) {
            const source=decodeUtf8(files.get(owner)!);
            files.set(owner, encodeUtf8(bindNoteDrawing(source, limits, vml?.id)));
        }
    }
    const hasModern=shared.sheets.some(sheet=>sheet.commentThreads?.some(t=>t.format==="modern"));
    const persons=part(workbook,MS+"/person","xl/persons/person.xml","application/vnd.ms-excel.person+xml",hasModern);
    if (persons) save(persons.path,'<personList xmlns="'+TC+'">'+[...people.values()].join("")+'</personList>');
    save("[Content_Types].xml",serializeXml(types,undefined,CT));
}
