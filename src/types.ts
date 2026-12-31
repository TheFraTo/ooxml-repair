export type Format = 'docx' | 'xlsx' | 'pptx';

/**
 * error: Office is likely to refuse the file or to offer a repair.
 * warning: against the specification, but Office usually copes.
 */
export type Severity = 'error' | 'warning';

export interface Finding {
  /** Stable identifier of the kind of defect, such as "element-order". */
  rule: string;
  severity: Severity;
  /** Name of the part inside the package, such as "word/document.xml". */
  part: string;
  /** XPath of the element concerned, when there is one. */
  path: string | null;
  /** Position in the part, for defects in the XML itself. */
  line: number | null;
  column: number | null;
  message: string;
  /** What `repair` does about it; null when it needs a human. */
  fix: { description: string; lossless: boolean } | null;
}

export interface Limits {
  /** Most entries in the archive. Default 20 000. */
  maxEntries?: number;
  /** Most bytes the archive may unpack to. Default 512 MiB. */
  maxTotalBytes?: number;
  /** Most XML nodes in the whole package. Default 8 000 000, or fewer when Node has less than 4 GB of heap. */
  maxNodes?: number;
  /** Deepest XML nesting. Default 1000. */
  maxDepth?: number;
}

export interface Options {
  limits?: Limits;
  /** Most findings listed in a report; the rest are counted. Default 1000. */
  maxFindings?: number;
}

export interface RepairOptions extends Options {
  /** Apply only the repairs that lose nothing. */
  losslessOnly?: boolean;
}

export interface Report {
  /** True when nothing was found that should make Office complain. */
  ok: boolean;
  /** False when the file could not be read as an Office document at all. */
  readable: boolean;
  format: Format | null;
  errors: number;
  warnings: number;
  findings: Finding[];
  /** Findings left out of the list because of `maxFindings`. */
  omitted: number;
  notes: string[];
}

export interface RepairResult {
  /**
   * clean: nothing to repair. repaired: no error is left.
   * partial: some errors are left. unrepairable: nothing could be done.
   */
  status: 'clean' | 'repaired' | 'partial' | 'unrepairable';
  /** The repaired file, or null when there is none. */
  output: Uint8Array | null;
  format: Format | null;
  fixed: Finding[];
  /** How many repairs were made, including those not listed in `fixed`. */
  fixedCount: number;
  /** What a new diagnosis of the output (or of the input, without output) still finds. */
  remaining: Finding[];
  notes: string[];
}
