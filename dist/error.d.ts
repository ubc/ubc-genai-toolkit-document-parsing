import { ToolkitError } from 'ubc-genai-toolkit-core';
import type { DocumentParsingLimits } from './types';
/**
 * Error indicating that the input file type is not supported by the module.
 */
export declare class UnsupportedFileTypeError extends ToolkitError {
    constructor(detectedType: string | undefined, filePath: string, details?: any);
}
/**
 * Generic error during the parsing process (e.g., file access issues, library errors).
 */
export declare class ParsingError extends ToolkitError {
    constructor(message: string, filePath: string, details?: any);
}
/**
 * The document is larger than one of the configured
 * {@link DocumentParsingLimits}. It extends {@link ParsingError}, with code
 * 413 (Payload Too Large).
 */
export declare class DocumentLimitError extends ParsingError {
    /** Which limit was exceeded. */
    readonly limit: keyof DocumentParsingLimits;
    /** The configured value of that limit. */
    readonly limitValue: number;
    /** The size found in the document, when known. */
    readonly actual?: number;
    constructor(limit: keyof DocumentParsingLimits, limitValue: number, actual: number | undefined, filePath: string, description: string);
}
//# sourceMappingURL=error.d.ts.map