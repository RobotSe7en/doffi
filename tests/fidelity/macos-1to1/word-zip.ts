import { readDocumentZip } from "@doffi/office";
import { writeOpcZip } from "../../../packages/office/src/document-zip.js";
export const strFromU8 = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
export const strToU8 = (text: string): Uint8Array => new TextEncoder().encode(text);
export const unzipSync = (bytes: Uint8Array): Record<string, Uint8Array> => Object.fromEntries(readDocumentZip(bytes));
export const zipSync = (files: Record<string, Uint8Array>): Uint8Array => writeOpcZip(new Map(Object.entries(files)));
