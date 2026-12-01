import { z } from "zod";
import { AnchorSchema, AnnotationSchema, AnnotationsSchema } from "./contracts/annotations.js";
import {
  AssetDescriptorSchema,
  DocumentManifestSchema,
  DocumentMetadataSchema,
} from "./contracts/document.js";
import { DocumentErrorDataSchema, DocumentEventSchema } from "./contracts/events.js";
import type { DocumentErrorCode } from "./contracts/events.js";
import { DocumentInteractionRequestSchema, EditProposalSchema } from "./contracts/interaction.js";
import {
  PresentationInteractionRequestSchema,
  PresentationEditProposalSchema,
} from "./contracts/presentation-interaction.js";
import {
  WorkbookInteractionRequestSchema,
  WorkbookEditProposalSchema,
} from "./contracts/workbook-interaction.js";
import {
  DocumentContentOperationSchema,
  DocumentOperationSchema,
  DocumentTransactionSchema,
} from "./contracts/operations.js";
import { FORMAT_VERSION, PROTOCOL_VERSION } from "./contracts/primitives.js";
import { DocumentError, summarizeIssues } from "./errors.js";

export interface ContractSchemas {
  readonly "asset-descriptor": typeof AssetDescriptorSchema;
  readonly "document-manifest": typeof DocumentManifestSchema;
  readonly "document-metadata": typeof DocumentMetadataSchema;
  readonly anchor: typeof AnchorSchema;
  readonly annotation: typeof AnnotationSchema;
  readonly annotations: typeof AnnotationsSchema;
  readonly "content-operation": typeof DocumentContentOperationSchema;
  readonly "document-operation": typeof DocumentOperationSchema;
  readonly "document-transaction": typeof DocumentTransactionSchema;
  readonly "interaction-request": typeof DocumentInteractionRequestSchema;
  readonly "edit-proposal": typeof EditProposalSchema;
  readonly "presentation-interaction-request": typeof PresentationInteractionRequestSchema;
  readonly "presentation-edit-proposal": typeof PresentationEditProposalSchema;
  readonly "workbook-interaction-request": typeof WorkbookInteractionRequestSchema;
  readonly "workbook-edit-proposal": typeof WorkbookEditProposalSchema;
  readonly "document-error": typeof DocumentErrorDataSchema;
  readonly "document-event": typeof DocumentEventSchema;
}
export const contractSchemas: Readonly<ContractSchemas> = Object.freeze({
  "asset-descriptor": AssetDescriptorSchema,
  "document-manifest": DocumentManifestSchema,
  "document-metadata": DocumentMetadataSchema,
  anchor: AnchorSchema,
  annotation: AnnotationSchema,
  annotations: AnnotationsSchema,
  "content-operation": DocumentContentOperationSchema,
  "document-operation": DocumentOperationSchema,
  "document-transaction": DocumentTransactionSchema,
  "interaction-request": DocumentInteractionRequestSchema,
  "edit-proposal": EditProposalSchema,
  "presentation-interaction-request": PresentationInteractionRequestSchema,
  "presentation-edit-proposal": PresentationEditProposalSchema,
  "workbook-interaction-request": WorkbookInteractionRequestSchema,
  "workbook-edit-proposal": WorkbookEditProposalSchema,
  "document-error": DocumentErrorDataSchema,
  "document-event": DocumentEventSchema,
});
export type ContractName = keyof typeof contractSchemas;
export type ContractValue<Name extends ContractName> = z.infer<(typeof contractSchemas)[Name]>;
export const CONTRACT_NAMES: readonly ContractName[] = Object.freeze(
  Object.keys(contractSchemas) as ContractName[],
);
const formatContracts: ReadonlySet<ContractName> = new Set([
  "asset-descriptor",
  "document-manifest",
  "document-metadata",
  "anchor",
  "annotation",
  "annotations",
]);

export interface ContractJsonSchema {
  readonly $schema: string;
  readonly $id: string;
  readonly [key: string]: unknown;
}

function schemaFor<Name extends ContractName>(name: Name): (typeof contractSchemas)[Name] {
  if (!Object.hasOwn(contractSchemas, name)) {
    throw new DocumentError("UnsupportedFeature", "Unknown structural contract.");
  }
  return contractSchemas[name];
}

function object(value: unknown): Record<string, unknown> | undefined {
  return value !== null && typeof value === "object" && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : undefined;
}

function checkVersion(value: unknown, supported: number): void {
  if (typeof value === "number" && Number.isSafeInteger(value) && value !== supported) {
    throw new DocumentError("UnsupportedVersion", "The declared version is not supported.");
  }
}

function checkEnvelope(name: ContractName, input: unknown): void {
  const data = object(input);
  if (!data) return;
  if (name === "document-manifest") {
    if (typeof data.format === "string" && data.format !== "doffi") {
      throw new DocumentError("UnsupportedFormat", "The document format is not supported.");
    }
    checkVersion(data.formatVersion, FORMAT_VERSION);
  }
  if (
    [
      "document-transaction",
      "interaction-request",
      "edit-proposal",
      "presentation-interaction-request",
      "presentation-edit-proposal",
      "workbook-interaction-request",
      "workbook-edit-proposal",
      "document-event",
    ].includes(name)
  ) {
    checkVersion(data.protocolVersion, PROTOCOL_VERSION);
  }
  if (name === "interaction-request") {
    const context = object(data.context);
    if (context) {
      checkVersion(context.formatVersion, FORMAT_VERSION);
      if (context.kind === "presentation" || context.kind === "workbook") {
        throw new DocumentError(
          "UnsupportedFeature",
          "This interaction context is not implemented yet.",
        );
      }
    }
  }
  if (name === "presentation-interaction-request" || name === "workbook-interaction-request") {
    const context = object(data.context);
    if (context) checkVersion(context.formatVersion, FORMAT_VERSION);
  }
}

function setPlainProp(
  target: Record<string, unknown>,
  key: PropertyKey,
  value: unknown,
): void {
  if (key === "__proto__") {
    Object.defineProperty(target, key, {
      value,
      enumerable: true,
      writable: true,
      configurable: true,
    });
  } else {
    (target as Record<PropertyKey, unknown>)[key] = value;
  }
}

interface ZodCheckLike {
  readonly _zod?: {
    readonly def?: {
      readonly check?: string;
      readonly minimum?: number;
      readonly maximum?: number;
      readonly length?: number;
      readonly when?: (payload: { value: unknown; issues: unknown[] }) => boolean;
    };
    readonly check?: (payload: { value: unknown; issues: unknown[] }) => unknown;
  };
}

function getSchemaChecks(schema: z.core.$ZodType): readonly ZodCheckLike[] | undefined {
  return (schema as unknown as { _zod?: { def?: { checks?: readonly ZodCheckLike[] } } })._zod?.def
    ?.checks;
}

function hasSchemaChecks(schema: z.core.$ZodType): boolean {
  const checks = getSchemaChecks(schema);
  return Boolean(checks && checks.length > 0);
}

// Zod collects every array item's issues before returning. Validate arrays one
// item at a time in a single pass, including arrays nested in objects and
// contract variants, so invalid input cannot build an issue list proportional
// to the array's length or read past the first invalid item.
// Cache schema structure only; leaf subtrees without arrays delegate once to Zod.
const arrayPaths = new WeakMap<z.core.$ZodType, boolean>();
function hasArrayPath(schema: z.core.$ZodType, visiting = new Set<z.core.$ZodType>()): boolean {
  const known = arrayPaths.get(schema);
  if (known !== undefined) return known;
  if (visiting.has(schema)) return false;
  visiting.add(schema);
  let found = false;
  if (schema instanceof z.ZodArray) {
    found = true;
  } else if (
    schema instanceof z.ZodOptional ||
    schema instanceof z.ZodNullable ||
    schema instanceof z.ZodDefault ||
    schema instanceof z.ZodPrefault ||
    schema instanceof z.ZodReadonly ||
    schema instanceof z.ZodNonOptional ||
    schema instanceof z.ZodCatch ||
    schema instanceof z.ZodLazy
  ) {
    found = hasArrayPath(schema.unwrap() as z.core.$ZodType, visiting);
  } else if (schema instanceof z.ZodPipe) {
    const def = schema._zod.def as unknown as { in: z.core.$ZodType; out: z.core.$ZodType };
    found = hasArrayPath(def.in, visiting) || hasArrayPath(def.out, visiting);
  } else if (schema instanceof z.ZodTuple) {
    const def = schema._zod.def as unknown as {
      items: readonly z.core.$ZodType[];
      rest?: z.core.$ZodType | null;
    };
    found =
      def.items.some((item) => hasArrayPath(item, visiting)) ||
      (def.rest ? hasArrayPath(def.rest, visiting) : false);
  } else if (schema instanceof z.ZodIntersection) {
    const def = schema._zod.def as unknown as { left: z.core.$ZodType; right: z.core.$ZodType };
    found = hasArrayPath(def.left, visiting) || hasArrayPath(def.right, visiting);
  } else if (schema instanceof z.ZodDiscriminatedUnion || schema instanceof z.ZodUnion) {
    found = schema.options.some((option) => hasArrayPath(option, visiting));
  } else if (schema instanceof z.ZodObject) {
    const catchall = (schema._zod.def as unknown as { catchall?: z.core.$ZodType }).catchall;
    found =
      Object.values(schema.shape).some((child) => hasArrayPath(child as z.core.$ZodType, visiting)) ||
      (catchall ? hasArrayPath(catchall, visiting) : false);
  } else if (schema instanceof z.ZodRecord) {
    found = hasArrayPath(schema.valueType as z.core.$ZodType, visiting);
  }
  visiting.delete(schema);
  arrayPaths.set(schema, found);
  return found;
}

interface DiscriminatedDispatch {
  readonly discriminator: string;
  readonly map: ReadonlyMap<unknown, z.core.$ZodType>;
  readonly fallback: readonly z.core.$ZodType[];
  readonly unionFallback: boolean;
}
const discriminatedDispatchCache = new WeakMap<z.ZodDiscriminatedUnion, DiscriminatedDispatch>();
function getDiscriminatedDispatch(schema: z.ZodDiscriminatedUnion): DiscriminatedDispatch {
  const known = discriminatedDispatchCache.get(schema);
  if (known) return known;
  const discriminator = schema.def.discriminator;
  const map = new Map<unknown, z.core.$ZodType>();
  const fallback: z.core.$ZodType[] = [];
  for (const option of schema.options) {
    if (option instanceof z.ZodObject) {
      const field = option.shape[discriminator];
      const def = (
        field as unknown as {
          _zod?: { def?: { type?: string; values?: readonly unknown[]; entries?: Record<string, unknown> } };
        }
      )?._zod?.def;
      if (def?.type === "literal" && Array.isArray(def.values)) {
        for (const value of def.values) if (!map.has(value)) map.set(value, option);
        continue;
      }
      if (def?.type === "enum" && def.entries) {
        for (const value of Object.values(def.entries)) if (!map.has(value)) map.set(value, option);
        continue;
      }
    }
    fallback.push(option);
  }
  const unionFallback = Boolean(
    (schema.def as unknown as { unionFallback?: boolean }).unionFallback,
  );
  const dispatch: DiscriminatedDispatch = { discriminator, map, fallback, unionFallback };
  discriminatedDispatchCache.set(schema, dispatch);
  return dispatch;
}

interface ObjectShapeMeta {
  readonly entries: readonly (readonly [string, z.core.$ZodType, boolean, boolean])[];
  readonly scalarIndices: readonly number[];
  readonly arrayIndices: readonly number[];
  readonly knownKeys: ReadonlySet<string>;
  readonly catchall: z.core.$ZodType | undefined;
  readonly catchallHasArrays: boolean;
  readonly strict: boolean;
  readonly hasChecks: boolean;
}
const objectMetaCache = new WeakMap<z.ZodObject, ObjectShapeMeta>();
function getObjectMeta(schema: z.ZodObject): ObjectShapeMeta {
  const known = objectMetaCache.get(schema);
  if (known) return known;
  const rawEntries = Object.entries(schema.shape) as [string, z.core.$ZodType][];
  const entries: (readonly [string, z.core.$ZodType, boolean, boolean])[] = [];
  const scalarIndices: number[] = [];
  const arrayIndices: number[] = [];
  const knownKeys = new Set<string>();
  for (let i = 0; i < rawEntries.length; i++) {
    const [key, child] = rawEntries[i]!;
    const skipWhenAbsent = child instanceof z.ZodOptional && !hasSchemaChecks(child);
    const arr = hasArrayPath(child);
    entries.push([key, child, skipWhenAbsent, arr]);
    knownKeys.add(key);
    if (arr) arrayIndices.push(i);
    else scalarIndices.push(i);
  }
  const zodDef = (schema as unknown as {
    _zod?: { def?: { catchall?: z.core.$ZodType; checks?: readonly unknown[] } };
  })._zod?.def;
  const rawCatchall = zodDef?.catchall;
  const catchallType = (rawCatchall as unknown as { _zod?: { def?: { type?: string } } })?._zod?.def
    ?.type;
  const strict = catchallType === "never";
  const catchall = rawCatchall && !strict ? rawCatchall : undefined;
  const catchallHasArrays = Boolean(catchall && hasArrayPath(catchall));
  const hasChecks = Boolean(zodDef?.checks?.length);
  const meta: ObjectShapeMeta = {
    entries,
    scalarIndices,
    arrayIndices,
    knownKeys,
    catchall,
    catchallHasArrays,
    strict,
    hasChecks,
  };
  objectMetaCache.set(schema, meta);
  return meta;
}

interface ArrayBoundsMeta {
  readonly min: number | undefined;
  readonly max: number | undefined;
  readonly exact: number | undefined;
  readonly otherChecks: readonly ZodCheckLike[];
}
const arrayBoundsCache = new WeakMap<z.ZodArray, ArrayBoundsMeta>();
function getArrayBounds(schema: z.ZodArray): ArrayBoundsMeta {
  const known = arrayBoundsCache.get(schema);
  if (known) return known;
  let min: number | undefined;
  let max: number | undefined;
  let exact: number | undefined;
  const otherChecks: ZodCheckLike[] = [];
  const checks = getSchemaChecks(schema);
  if (checks) {
    for (let i = 0; i < checks.length; i++) {
      const check = checks[i]!;
      const def = check._zod?.def;
      if (def?.check === "min_length" && typeof def.minimum === "number")
        min = min === undefined ? def.minimum : Math.max(min, def.minimum);
      else if (def?.check === "max_length" && typeof def.maximum === "number")
        max = max === undefined ? def.maximum : Math.min(max, def.maximum);
      else if (def?.check === "length_equals" && typeof def.length === "number")
        exact = def.length;
      else otherChecks.push(check);
    }
  }
  const meta: ArrayBoundsMeta = { min, max, exact, otherChecks };
  arrayBoundsCache.set(schema, meta);
  return meta;
}

type ParseOutcome =
  | { readonly ok: true; readonly value: unknown }
  | { readonly ok: false; readonly issues: z.ZodIssue[]; readonly insideArray: boolean };

function prefixIssues(path: readonly PropertyKey[], issues: readonly z.ZodIssue[]): z.ZodIssue[] {
  return issues.map((issue) => {
    const existing = Array.isArray(issue.path) ? issue.path : [];
    const code = typeof issue.code === "string" ? issue.code : "custom";
    if (!path.length && Array.isArray(issue.path) && typeof issue.code === "string") return issue;
    return {
      ...issue,
      code,
      path: path.length ? [...path, ...existing] : existing,
    } as z.ZodIssue;
  });
}

function runCheckList(
  checks: readonly ZodCheckLike[] | undefined,
  value: unknown,
  path: readonly PropertyKey[],
  insideArray: boolean,
): ParseOutcome {
  if (!checks?.length) return { ok: true, value };
  const payload = { value, issues: [] as z.ZodIssue[] };
  let aborted = false;
  for (let i = 0; i < checks.length; i++) {
    const ch = checks[i];
    const when = ch?._zod?.def?.when;
    if (when) {
      if (!when(payload)) continue;
    } else if (aborted) {
      continue;
    }
    const prevLen = payload.issues.length;
    ch?._zod?.check?.(payload);
    if (payload.issues.length > prevLen && !aborted) {
      for (let j = prevLen; j < payload.issues.length; j++) {
        if (!(payload.issues[j] as { continue?: boolean }).continue) {
          aborted = true;
          break;
        }
      }
    }
  }
  if (!payload.issues.length) return { ok: true, value: payload.value };
  return { ok: false, issues: prefixIssues(path, payload.issues), insideArray };
}

function runSchemaChecks(
  schema: z.core.$ZodType,
  value: unknown,
  path: readonly PropertyKey[],
  insideArray: boolean,
): ParseOutcome {
  return runCheckList(getSchemaChecks(schema), value, path, insideArray);
}

function isPlainRecordValue(value: unknown): value is Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) return false;
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

function mergeIntersectionValues(
  a: unknown,
  b: unknown,
): { readonly valid: true; readonly data: unknown } | { readonly valid: false; readonly mergeErrorPath: PropertyKey[] } {
  if (a === b) return { valid: true, data: a };
  if (a instanceof Date && b instanceof Date && +a === +b) return { valid: true, data: a };
  if (isPlainRecordValue(a) && isPlainRecordValue(b)) {
    const newObj: Record<string, unknown> = {};
    for (const key of Object.keys(a)) setPlainProp(newObj, key, a[key]);
    for (const key of Object.keys(b)) {
      if (Object.hasOwn(a, key)) {
        const sharedValue = mergeIntersectionValues(a[key], b[key]);
        if (!sharedValue.valid) {
          return { valid: false, mergeErrorPath: [key, ...sharedValue.mergeErrorPath] };
        }
        setPlainProp(newObj, key, sharedValue.data);
      } else {
        setPlainProp(newObj, key, b[key]);
      }
    }
    return { valid: true, data: newObj };
  }
  if (Array.isArray(a) && Array.isArray(b)) {
    if (a.length !== b.length) return { valid: false, mergeErrorPath: [] };
    const newArray = new Array<unknown>(a.length);
    for (let index = 0; index < a.length; index++) {
      const sharedValue = mergeIntersectionValues(a[index], b[index]);
      if (!sharedValue.valid) {
        return { valid: false, mergeErrorPath: [index, ...sharedValue.mergeErrorPath] };
      }
      newArray[index] = sharedValue.data;
    }
    return { valid: true, data: newArray };
  }
  return { valid: false, mergeErrorPath: [] };
}

function validateUnionOptions(
  schema: z.ZodUnion | z.ZodDiscriminatedUnion,
  input: unknown,
  path: PropertyKey[],
  inArray: boolean,
): ParseOutcome {
  if (schema.options.length === 1) {
    const single = validateSinglePass(schema.options[0]!, input, path, inArray);
    return single.ok ? runSchemaChecks(schema, single.value, path, inArray) : single;
  }
  let firstArrayFailure: ParseOutcome | undefined;
  for (let i = 0; i < schema.options.length; i++) {
    // Pass false for the nested array flag so an outer array does not cause an option's
    // scalar/strict failure to overshadow a later option's deep nested-array error.
    const outcome = validateSinglePass(schema.options[i]!, input, path, false);
    if (outcome.ok) return runSchemaChecks(schema, outcome.value, path, inArray);
    if (!firstArrayFailure && outcome.insideArray) firstArrayFailure = outcome;
  }
  if (firstArrayFailure) return firstArrayFailure;
  return {
    ok: false,
    issues: [
      {
        code: "invalid_union",
        path: [...path],
        message: "Invalid union",
        errors: [],
      } as unknown as z.ZodIssue,
    ],
    insideArray: inArray,
  };
}

function validateSinglePass(
  schema: z.core.$ZodType,
  input: unknown,
  path: PropertyKey[],
  inArray: boolean,
): ParseOutcome {
  if (!hasArrayPath(schema)) {
    const result = z.safeParse(schema, input);
    if (result.success) return { ok: true, value: result.data };
    return { ok: false, issues: prefixIssues(path, result.error.issues), insideArray: inArray };
  }
  if (schema instanceof z.ZodOptional) {
    if (input === undefined) return runSchemaChecks(schema, undefined, path, inArray);
    const inner = validateSinglePass(schema.unwrap() as z.core.$ZodType, input, path, inArray);
    return inner.ok ? runSchemaChecks(schema, inner.value, path, inArray) : inner;
  }
  if (schema instanceof z.ZodNullable) {
    if (input === null) return runSchemaChecks(schema, null, path, inArray);
    const inner = validateSinglePass(schema.unwrap() as z.core.$ZodType, input, path, inArray);
    return inner.ok ? runSchemaChecks(schema, inner.value, path, inArray) : inner;
  }
  if (schema instanceof z.ZodDefault || schema instanceof z.ZodPrefault || schema instanceof z.ZodNonOptional) {
    if (input === undefined) {
      const result = z.safeParse(schema, undefined);
      if (result.success) return { ok: true, value: result.data };
      return { ok: false, issues: prefixIssues(path, result.error.issues), insideArray: inArray };
    }
    const inner = validateSinglePass(schema.unwrap() as z.core.$ZodType, input, path, inArray);
    return inner.ok ? runSchemaChecks(schema, inner.value, path, inArray) : inner;
  }
  if (schema instanceof z.ZodReadonly) {
    const inner = validateSinglePass(schema.unwrap() as z.core.$ZodType, input, path, inArray);
    if (!inner.ok) return inner;
    const frozen =
      inner.value !== null && typeof inner.value === "object"
        ? Object.freeze(inner.value)
        : inner.value;
    return runSchemaChecks(schema, frozen, path, inArray);
  }
  if (schema instanceof z.ZodCatch) {
    const inner = validateSinglePass(schema.unwrap() as z.core.$ZodType, input, path, inArray);
    if (inner.ok) {
      const checked = runSchemaChecks(schema, inner.value, path, inArray);
      if (checked.ok) return checked;
    }
    const result = z.safeParse(schema, input);
    if (result.success) return { ok: true, value: result.data };
    return { ok: false, issues: prefixIssues(path, result.error.issues), insideArray: inArray };
  }
  if (schema instanceof z.ZodPipe) {
    const def = schema._zod.def as unknown as { in: z.core.$ZodType; out: z.core.$ZodType };
    const first = validateSinglePass(def.in, input, path, inArray);
    if (!first.ok) return first;
    const second = validateSinglePass(def.out, first.value, path, inArray);
    return second.ok ? runSchemaChecks(schema, second.value, path, inArray) : second;
  }
  if (schema instanceof z.ZodLazy) {
    const inner = validateSinglePass(schema.unwrap() as z.core.$ZodType, input, path, inArray);
    return inner.ok ? runSchemaChecks(schema, inner.value, path, inArray) : inner;
  }
  if (schema instanceof z.ZodIntersection) {
    const def = schema._zod.def as unknown as { left: z.core.$ZodType; right: z.core.$ZodType };
    const left = validateSinglePass(def.left, input, path, inArray);
    if (!left.ok) return left;
    const right = validateSinglePass(def.right, input, path, inArray);
    if (!right.ok) return right;
    const merged = mergeIntersectionValues(left.value, right.value);
    if (!merged.valid) {
      throw new Error(
        `Unmergable intersection. Error path: ${JSON.stringify(merged.mergeErrorPath)}`,
      );
    }
    return runSchemaChecks(schema, merged.data, path, inArray);
  }
  if (schema instanceof z.ZodTuple) {
    if (!Array.isArray(input)) {
      return {
        ok: false,
        issues: [
          {
            code: "invalid_type",
            expected: "tuple",
            path: [...path],
            message: "Expected tuple",
          } as unknown as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    const def = schema._zod.def as unknown as {
      items: readonly z.core.$ZodType[];
      rest?: z.core.$ZodType | null;
    };
    const items = def.items;
    let optStart = items.length;
    for (let i = items.length - 1; i >= 0; i--) {
      if ((items[i] as { _zod?: { optin?: string } })?._zod?.optin !== "optional") break;
      optStart = i;
    }
    if (!def.rest) {
      const tooBig = input.length > items.length;
      const tooSmall = input.length < optStart;
      if (tooBig || tooSmall) {
        return {
          ok: false,
          issues: [
            {
              code: tooBig ? "too_big" : "too_small",
              origin: "array",
              ...(tooBig ? { maximum: items.length } : { minimum: items.length }),
              path: [...path],
              message: "Invalid tuple length",
            } as unknown as z.ZodIssue,
          ],
          insideArray: inArray,
        };
      }
    }
    const out: unknown[] = [];
    for (let i = 0; i < items.length; i++) {
      if (i >= input.length && i >= optStart) continue;
      path.push(i);
      const outcome = validateSinglePass(items[i]!, input[i], path, true);
      path.pop();
      if (!outcome.ok) return outcome;
      out[i] = outcome.value;
    }
    if (def.rest) {
      for (let i = items.length; i < input.length; i++) {
        path.push(i);
        const outcome = validateSinglePass(def.rest, input[i], path, true);
        path.pop();
        if (!outcome.ok) return outcome;
        out[i] = outcome.value;
      }
    }
    return runSchemaChecks(schema, out, path, inArray);
  }
  if (schema instanceof z.ZodDiscriminatedUnion) {
    const data = object(input);
    if (!data) {
      return {
        ok: false,
        issues: [
          {
            code: "invalid_type",
            expected: "object",
            path: [...path],
            message: "Invalid input",
          } as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    const dispatch = getDiscriminatedDispatch(schema);
    const discValue = Object.hasOwn(data, dispatch.discriminator)
      ? data[dispatch.discriminator]
      : undefined;
    let matched = dispatch.map.get(discValue);
    if (!matched && dispatch.fallback.length) {
      for (let i = 0; i < dispatch.fallback.length; i++) {
        const option = dispatch.fallback[i]!;
        if (
          option instanceof z.ZodObject &&
          option.shape[dispatch.discriminator].safeParse(discValue).success
        ) {
          matched = option;
          break;
        }
      }
    }
    if (!matched) {
      if (dispatch.unionFallback) return validateUnionOptions(schema, input, path, inArray);
      return {
        ok: false,
        issues: [
          {
            code: "invalid_union",
            path: [...path, dispatch.discriminator],
            message: "Invalid union",
            errors: [],
          } as unknown as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    const outcome = validateSinglePass(matched, input, path, inArray);
    return outcome.ok ? runSchemaChecks(schema, outcome.value, path, inArray) : outcome;
  }
  if (schema instanceof z.ZodUnion) {
    return validateUnionOptions(schema, input, path, inArray);
  }
  if (schema instanceof z.ZodObject) {
    const meta = getObjectMeta(schema);
    const data = object(input);
    if (!data) {
      return {
        ok: false,
        issues: [
          {
            code: "invalid_type",
            expected: "object",
            path: [...path],
            message: "Invalid input",
          } as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    if (meta.strict) {
      let unknownKeys: string[] | undefined;
      for (const key of Object.keys(data)) {
        if (!meta.knownKeys.has(key)) {
          (unknownKeys ??= []).push(key);
        }
      }
      if (unknownKeys) {
        return {
          ok: false,
          issues: [
            {
              code: "unrecognized_keys",
              keys: unknownKeys,
              path: [...path],
              message: "Unrecognized keys",
            } as z.ZodIssue,
          ],
          insideArray: inArray,
        };
      }
    }
    const entries = meta.entries;
    const values = new Array<unknown>(entries.length);
    const present = new Uint8Array(entries.length);
    // Validate non-array fields first so non-matching union variants reject before touching arrays.
    for (let i = 0; i < meta.scalarIndices.length; i++) {
      const idx = meta.scalarIndices[i]!;
      const [key, child, skipWhenAbsent] = entries[idx]!;
      const hasKey = Object.hasOwn(data, key);
      if (!hasKey && skipWhenAbsent) continue;
      const val = hasKey ? data[key] : undefined;
      path.push(key);
      const outcome = validateSinglePass(child, val, path, inArray);
      path.pop();
      if (!outcome.ok) return outcome;
      if (outcome.value !== undefined || hasKey) {
        values[idx] = outcome.value;
        present[idx] = 1;
      }
    }
    let catchallEntries: [string, unknown][] | undefined;
    if (meta.catchall && !meta.catchallHasArrays) {
      for (const key of Object.keys(data)) {
        if (meta.knownKeys.has(key)) continue;
        path.push(key);
        const outcome = validateSinglePass(meta.catchall, data[key], path, inArray);
        path.pop();
        if (!outcome.ok) return outcome;
        if (key !== "__proto__") (catchallEntries ??= []).push([key, outcome.value]);
      }
    }
    for (let i = 0; i < meta.arrayIndices.length; i++) {
      const idx = meta.arrayIndices[i]!;
      const [key, child, skipWhenAbsent] = entries[idx]!;
      const hasKey = Object.hasOwn(data, key);
      if (!hasKey && skipWhenAbsent) continue;
      const val = hasKey ? data[key] : undefined;
      path.push(key);
      const outcome = validateSinglePass(child, val, path, inArray);
      path.pop();
      if (!outcome.ok) return outcome;
      if (outcome.value !== undefined || hasKey) {
        values[idx] = outcome.value;
        present[idx] = 1;
      }
    }
    if (meta.catchall && meta.catchallHasArrays) {
      for (const key of Object.keys(data)) {
        if (meta.knownKeys.has(key)) continue;
        path.push(key);
        const outcome = validateSinglePass(meta.catchall, data[key], path, inArray);
        path.pop();
        if (!outcome.ok) return outcome;
        if (key !== "__proto__") (catchallEntries ??= []).push([key, outcome.value]);
      }
    }
    const out: Record<string, unknown> = {};
    for (let i = 0; i < entries.length; i++) {
      if (present[i]) setPlainProp(out, entries[i]![0], values[i]);
    }
    if (catchallEntries) {
      for (let i = 0; i < catchallEntries.length; i++) {
        const [key, value] = catchallEntries[i]!;
        setPlainProp(out, key, value);
      }
    }
    return meta.hasChecks ? runSchemaChecks(schema, out, path, inArray) : { ok: true, value: out };
  }
  if (schema instanceof z.ZodArray) {
    if (!Array.isArray(input)) {
      return {
        ok: false,
        issues: [
          {
            code: "invalid_type",
            expected: "array",
            path: [...path],
            message: "Expected array",
          } as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    const bounds = getArrayBounds(schema);
    if (bounds.exact !== undefined && input.length !== bounds.exact) {
      return {
        ok: false,
        issues: [
          {
            code: input.length < bounds.exact ? "too_small" : "too_big",
            origin: "array",
            path: [...path],
            message: "Invalid array length",
          } as unknown as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    if (bounds.min !== undefined && input.length < bounds.min) {
      return {
        ok: false,
        issues: [
          {
            code: "too_small",
            origin: "array",
            minimum: bounds.min,
            path: [...path],
            message: "Too small",
          } as unknown as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    if (bounds.max !== undefined && input.length > bounds.max) {
      return {
        ok: false,
        issues: [
          {
            code: "too_big",
            origin: "array",
            maximum: bounds.max,
            path: [...path],
            message: "Too big",
          } as unknown as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    const out = new Array<unknown>(input.length);
    for (let index = 0; index < input.length; index++) {
      path.push(index);
      const outcome = validateSinglePass(schema.element, input[index], path, true);
      path.pop();
      if (!outcome.ok) return outcome;
      out[index] = outcome.value;
    }
    return bounds.otherChecks.length
      ? runCheckList(bounds.otherChecks, out, path, inArray)
      : { ok: true, value: out };
  }
  if (schema instanceof z.ZodRecord) {
    if (!isPlainRecordValue(input)) {
      return {
        ok: false,
        issues: [
          {
            code: "invalid_type",
            expected: "record",
            path: [...path],
            message: "Expected record",
          } as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    const out: Record<string, unknown> = {};
    const keyValues = (schema.keyType as unknown as { _zod?: { values?: ReadonlySet<PropertyKey> } })
      ?._zod?.values;
    if (keyValues) {
      const recordInput = input as Record<PropertyKey, unknown>;
      for (const key of keyValues) {
        if (typeof key !== "string" && typeof key !== "number" && typeof key !== "symbol") continue;
        const hasKey = Object.hasOwn(input, key);
        const val = hasKey ? recordInput[key] : undefined;
        path.push(key);
        const outcome = validateSinglePass(schema.valueType as z.core.$ZodType, val, path, inArray);
        path.pop();
        if (!outcome.ok) return outcome;
        setPlainProp(out, key, outcome.value);
      }
      let unrecognized: string[] | undefined;
      for (const key of Object.keys(input)) {
        if (!keyValues.has(key)) (unrecognized ??= []).push(key);
      }
      if (unrecognized) {
        return {
          ok: false,
          issues: [
            {
              code: "unrecognized_keys",
              keys: unrecognized,
              path: [...path],
              message: "Unrecognized keys",
            } as z.ZodIssue,
          ],
          insideArray: inArray,
        };
      }
      return runSchemaChecks(schema, out, path, inArray);
    }
    for (const key of Object.keys(input)) {
      if (key === "__proto__") continue;
      const keyResult = z.safeParse(schema.keyType as z.core.$ZodType, key);
      if (!keyResult.success) {
        return {
          ok: false,
          issues: [
            {
              code: "invalid_key",
              origin: "record",
              path: [...path, key],
              issues: keyResult.error.issues,
              message: "Invalid key",
            } as unknown as z.ZodIssue,
          ],
          insideArray: inArray,
        };
      }
      path.push(key);
      const outcome = validateSinglePass(
        schema.valueType as z.core.$ZodType,
        input[key],
        path,
        inArray,
      );
      path.pop();
      if (!outcome.ok) return outcome;
      setPlainProp(out, keyResult.data as PropertyKey, outcome.value);
    }
    return runSchemaChecks(schema, out, path, inArray);
  }
  const result = z.safeParse(schema, input);
  if (result.success) return { ok: true, value: result.data };
  return { ok: false, issues: prefixIssues(path, result.error.issues), insideArray: inArray };
}

/** Structural validation only; it does not open a package or execute an operation. */
export function parseContract<Name extends ContractName>(
  name: Name,
  input: unknown,
): ContractValue<Name> {
  const schema = schemaFor(name);
  checkEnvelope(name, input);
  const code: DocumentErrorCode = [
    "edit-proposal",
    "presentation-edit-proposal",
    "workbook-edit-proposal",
  ].includes(name)
    ? "InvalidProposal"
    : ["content-operation", "document-operation", "document-transaction"].includes(name)
      ? "InvalidOperation"
      : "InvalidDocument";
  const path: PropertyKey[] = [];
  const outcome = validateSinglePass(schema, input, path, false);
  if (outcome.ok) {
    // The selected registry entry determines the corresponding generic output.
    return outcome.value as ContractValue<Name>;
  }
  throw new DocumentError(code, "Invalid " + name + " data.", summarizeIssues(outcome.issues));
}

/** Each call produces a self-contained schema with no network references or relaxed checks. */
export function getContractJsonSchema(name: ContractName): ContractJsonSchema {
  const schema = z.toJSONSchema(schemaFor(name), {
    target: "draft-2020-12",
    io: "input",
    unrepresentable: "throw",
    cycles: "throw",
    reused: "inline",
  });
  return {
    ...schema,
    $schema: "https://json-schema.org/draft/2020-12/schema",
    $id:
      "urn:doffi:contract:" +
      name +
      ":" +
      (formatContracts.has(name) ? FORMAT_VERSION : PROTOCOL_VERSION),
  };
}
