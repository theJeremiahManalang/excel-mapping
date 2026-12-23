import type { ParseLimits, WorkbookAdapter } from "../adapters/types.js";
import type { ValueMode } from "../grid/types.js";
import type { SupportedSpecVersion } from "../spec/version.js";

export type WarningCode =
  | "RANGE_TRUNCATED"
  | "HEADER_MISMATCH"
  | "HEADER_NOT_FOUND"
  | "EMPTY_RESULT"
  | "MERGED_CELL_ADJUSTED";

export interface Warning {
  readonly code: WarningCode;
  readonly mappingKey: string;
  readonly message: string;
  readonly details?: Readonly<Record<string, unknown>> | undefined;
}

export interface ExtractFromGridOptions {
  readonly sheetName?: string | undefined;
  readonly valueMode?: ValueMode | undefined;
  readonly trim?: boolean | undefined;
  readonly skipHiddenRows?: boolean | undefined;
  readonly strict?: boolean | undefined;
  /** Optional mapping key (or array of keys, or `"*"`) to extract instead of all mappings. */
  readonly mappingKey?: string | readonly string[] | undefined;
  /** Optional column keys to keep for continuous mappings (`["*"]` or omitted keeps all). Rejected on single mappings. */
  readonly columns?: readonly string[] | undefined;
}

export interface ExtractOptions {
  /** Override the sheet specified in config (name or 0-based index). */
  readonly sheet?: string | number | null | undefined;
  readonly valueMode?: ValueMode | undefined;
  readonly trim?: boolean | undefined;
  readonly skipHiddenRows?: boolean | undefined;
  readonly strict?: boolean | undefined;
  /** Optional mapping key (or array of keys, or `"*"`) to extract instead of all mappings. */
  readonly mappingKey?: string | readonly string[] | undefined;
  /** Optional column keys to keep for continuous mappings (`["*"]` or omitted keeps all). Rejected on single mappings. */
  readonly columns?: readonly string[] | undefined;
  readonly limits?: ParseLimits | undefined;
  readonly adapter?: WorkbookAdapter | undefined;
}

export interface ExtractMeta {
  readonly sheet: string;
  readonly rowsRead: number;
  readonly specVersion: SupportedSpecVersion;
}

export interface ExtractResult {
  readonly fields: Record<string, unknown>;
  readonly warnings: readonly Warning[];
  readonly meta: ExtractMeta;
}
