import { z } from "zod";
import { WorkbookRangeSchema, WorkbookCoordinateSchema } from "../../contracts/workbook-coordinates.js";
import { createOpaqueId } from "../../identifiers.js";
import { DocumentError } from "../../errors.js";
import { workbookV3ShiftRange } from "./structure.js";
import type { WorkbookV3Catalog, WorkbookV3AxisEdit } from "./structure.js";
import type { WorkbookSheetRange, WorkbookSheetDescriptor } from "./types.js";

const body = z.string().max(32767).refine(value => !/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(value));
const name = z.string().trim().min(1).max(255).refine(value => !/tc=\{/i.test(value));
const range = WorkbookRangeSchema.refine(r => r.from.row <= r.to.row && r.from.column <= r.to.column);
const guid = z.string().regex(/^\{[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}\}$/i);
const message = z.strictObject({
    id: guid, personId: guid.optional(), author: z.string().max(32767), text: body, date: z.string().optional(),
    parentId: guid.optional(), edited: z.boolean().optional(), resolved: z.boolean().optional(),
});
export const threadSchema = z.strictObject({
    id: z.string().min(1), format: z.enum(["classic","modern"]), range: range.optional(),
    status: z.enum(["open","resolved","needs_reanchor"]), previousStatus: z.enum(["open","resolved"]).optional(),
    root: message, replies: z.array(message), version: z.string().min(1), original: WorkbookCoordinateSchema.optional(),
});
export type WorkbookV3CommentThread = z.infer<typeof threadSchema>;
const target = {id:z.string().min(1), version:z.string().min(1)};
const text = body.refine(value => !!value.trim());
export const commentEditSchema = z.discriminatedUnion("kind", [
    z.strictObject({kind:z.literal("add"), format:z.enum(["classic","modern"]), range, text, author:name}),
    z.strictObject({kind:z.literal("reply"), ...target, text, author:name}),
    z.strictObject({kind:z.literal("edit"), ...target, replyId:guid.optional(), text}),
    z.strictObject({kind:z.literal("delete"), ...target, replyId:guid.optional()}),
    z.strictObject({kind:z.literal("resolve"), ...target, resolved:z.boolean()}),
    z.strictObject({kind:z.literal("reanchor"), ...target, range}),
]);
export type WorkbookV3CommentEdit = z.infer<typeof commentEditSchema>;
type Commands = {kind:"clear";ranges:readonly WorkbookSheetRange[]} |
    {kind:"copy"|"cut";range:WorkbookSheetRange;target:{sheetId:string;row:number;column:number};id:string} |
    {kind:"comment";sheetId:string;edit:WorkbookV3CommentEdit};
const uuid = () => "{" + createOpaqueId().toUpperCase() + "}";
const invalid = (message:string):never => {throw new DocumentError("InvalidOperation",message);};
const missing = ():never => { throw new DocumentError("RevisionConflict","The comment changed during review."); };

export function workbookCommentThreads(sheet: WorkbookSheetDescriptor, edits:readonly WorkbookV3AxisEdit[] = []): readonly WorkbookV3CommentThread[] {
    const threads = sheet.commentThreads ?? [];
    if (!threads.length || (sheet.commentAxis ?? 0) === edits.length) return threads;
    return threads.map(thread => {
        let current = thread.range;
        for (let i = sheet.commentAxis ?? 0; current && i < edits.length; i++) {
            const edit = edits[i]!;
            if (edit.sheetId === sheet.sheetId) current = workbookV3ShiftRange(current,edit);
        }
        if (current) return {...thread,range:current};
        const {range:_, ...rest} = thread;
        return {...rest,status:"needs_reanchor", previousStatus:thread.status === "resolved" ? "resolved" : thread.previousStatus ?? "open"};
    });
}
function createMessage(author:string, text:string) {
    return { id:uuid(), personId:uuid(), author, text, date:new Date().toISOString(), edited:true };
}
function apply(threads:WorkbookV3CommentThread[], edit:WorkbookV3CommentEdit) {
    if (edit.kind === "add") {
        const root=createMessage(edit.author, edit.text);
        threads.push({id:(edit.format === "modern" ? "xlsx-thread-" : "xlsx-note-")+root.id, version:uuid(), root,
            format:edit.format, status:"open", range:edit.range, replies:[]});
        return;
    }
    const i=threads.findIndex(t=>t.id===edit.id), thread=threads[i];
    if (!thread || thread.version!==edit.version) return missing();
    const next={...thread,version:uuid()};
    threads[i]=next;
    if (edit.kind==="delete" && !edit.replyId) { threads.splice(i,1); return; }
    if (edit.kind==="reanchor") {
        next.range=edit.range;
        next.status=thread.status==="needs_reanchor" ? thread.previousStatus ?? "open" : thread.status;
        delete next.previousStatus;
        return;
    }
    if (thread.status==="needs_reanchor") return invalid("Reanchor the comment first.");
    if (edit.kind==="edit" && !edit.replyId) {next.root={...next.root,text:edit.text,edited:true}; return;}
    if (thread.format!=="modern") return invalid("Notes do not support replies or resolution.");
    if (edit.kind==="resolve") {next.status=edit.resolved ? "resolved" : "open"; return;}
    if (edit.kind==="reply") {
        if (thread.status!=="open") return invalid("Reopen the thread first.");
        next.replies=[...thread.replies,{...createMessage(edit.author,edit.text),parentId:thread.root.id}]; return;
    }
    const reply=thread.replies.find(r=>r.id===edit.replyId);
    if (!reply) return missing();
    next.replies=edit.kind==="edit" ? thread.replies.map(r=>r===reply ? {...r,text:edit.text,edited:true} : r) :
        thread.replies.filter(r=>r!==reply).map(r=>r.parentId===reply.id ? {...r,parentId:reply.parentId ?? thread.root.id} : r);
}

function contains(area: WorkbookSheetRange, t:WorkbookV3CommentThread):boolean {
    const at=t.range?.from;
    return !!at && at.row>=area.from.row && at.row<=area.to.row && at.column>=area.from.column && at.column<=area.to.column;
}
function duplicate(thread:WorkbookV3CommentThread):WorkbookV3CommentThread {
    const ids=new Map([thread.root,...thread.replies].map(m=>[m.id,uuid()]));
    const clone=(m:typeof thread.root)=>({...m,id:ids.get(m.id)!,edited:true,...(m.parentId ? {parentId:ids.get(m.parentId) ?? ids.get(thread.root.id)!}:{})});
    const root=clone(thread.root);
    const {original:_, ...rest}=thread;
    return {...rest, id:(thread.format==="modern" ? "xlsx-thread-" : "xlsx-note-")+root.id, version:uuid(), root,replies:thread.replies.map(clone)};
}
export function cloneWorkbookComments(sheet:WorkbookSheetDescriptor, axes:readonly WorkbookV3AxisEdit[]):readonly WorkbookV3CommentThread[] {
    return workbookCommentThreads(sheet,axes).map(duplicate);
}
/** Execute at the same transaction boundary as an accompanying cut, clear or paste. */
export function editWorkbookComments(catalog:WorkbookV3Catalog, action:Commands):WorkbookV3Catalog {
    const changed=new Map<string,WorkbookV3CommentThread[]>();
    const get=(id:string) => {
        const known=changed.get(id); if (known) return known;
        const sheet=catalog.sheets.find(s=>s.sheetId===id) ?? invalid("Missing comment sheet.");
        const result=workbookCommentThreads(sheet,catalog.axisEdits).slice();
        changed.set(id,result);
        return result;
    };
    if (action.kind==="comment") apply(get(action.sheetId),commentEditSchema.parse(action.edit));
    else if (action.kind==="clear") {
        for (const r of action.ranges) changed.set(r.sheetId,get(r.sheetId).filter(t=>!contains(r,t)));
    } else {
        const {range:src,target:dest}=action;
        const source=get(src.sheetId), matches=source.filter(t=>contains(src,t));
        if (action.kind==="cut") changed.set(src.sheetId,source.filter(t=>!contains(src,t)));
        const move=(point:typeof src.from)=>WorkbookCoordinateSchema.parse({row:point.row+dest.row-src.from.row,column:point.column+dest.column-src.from.column});
        const out=get(dest.sheetId);
        for (const item of matches) {
            const original=action.kind==="copy" ? duplicate(item):item;
            const {from,to}=item.range!;
            const position={from:move(from),to:move(to)};
            const index=out.findIndex(t=>t.range?.from.row===position.from.row && t.range.from.column===position.from.column);
            if (index>=0) out.splice(index,1);
            out.push({...original,version:uuid(),range:position});
        }
    }
    return {...catalog,sheets:catalog.sheets.map(sheet=>{
        const list=changed.get(sheet.sheetId); if (!list) return sheet;
        const seen=new Set<number>();
        for (const t of list) if (t.range && t.status!=="needs_reanchor") {
            const key=t.range.from.row*16384+t.range.from.column;
            if (seen.has(key)) invalid("This cell already has a comment or note.");
            seen.add(key);
        }
        return {...sheet,commentThreads:list,commentAxis:catalog.axisEdits.length,commentsChanged:true};
    })};
}
