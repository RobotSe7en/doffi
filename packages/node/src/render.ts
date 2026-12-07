import type { ConversionErrorCode, RenderLimits } from "@doffi/render/contracts";

/** Host-authorized font asset for Node PDF/PNG rendering. Never supplied by untrusted conversion requests. */
export interface NodeWebFont {
  readonly family: string;
  readonly aliases?: readonly string[];
  readonly weight?: string;
  readonly style?: string;
  readonly equivalentAliases?: boolean;
  readonly fallbackOnly?: boolean;
  readonly path?: string;
  readonly load?: () => Promise<Uint8Array | ArrayBuffer> | Uint8Array | ArrayBuffer;
}

export type { ConversionErrorCode } from "@doffi/render/contracts";
export class ConversionError extends Error {
  readonly code: ConversionErrorCode;
  constructor(code: ConversionErrorCode, message: string) { super(message.slice(0, 256)); this.name = "ConversionError"; this.code = code; }
  toJSON(): { code: ConversionErrorCode; message: string } { return { code: this.code, message: this.message }; }
}
export interface ConverterOptions {
  /** Host configuration, never a path supplied by an untrusted conversion request. */
  readonly browserExecutable?: string;
  readonly browserChannel?: string;
  readonly webFonts?: readonly NodeWebFont[];
  readonly maxConcurrency?: number;
  readonly timeoutMs?: number;
  readonly maxInputBytes?: number;
  readonly maxOutputBytes?: number;
  readonly maxPixels?: number;
  readonly limits?: Partial<RenderLimits>;
}
