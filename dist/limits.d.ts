import type { DocumentParsingLimits } from './types';
/**
 * Default size limits. They are set well above what real course documents
 * reach, so that only extreme files are refused.
 */
export declare const DEFAULT_DOCUMENT_PARSING_LIMITS: Readonly<DocumentParsingLimits>;
/**
 * Combines caller-supplied limits with the defaults. Values that are not
 * positive numbers (undefined, NaN, 0, negative) fall back to the default;
 * `Infinity` turns a limit off.
 */
export declare function resolveLimits(overrides: Partial<DocumentParsingLimits> | undefined): DocumentParsingLimits;
//# sourceMappingURL=limits.d.ts.map