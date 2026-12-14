const MiB = 1024 * 1024;

// Large native tables and the per-document dictionaries travel locally.
// Op logs and collaboration frames keep their independent, smaller limits.
export const PERSISTED_DATA_LIMITS = { maxBytes: 96 * MiB, maxValues: 6_000_000 } as const;
export const DEFAULT_LOCAL_MESSAGE_BYTES = 128 * MiB;
