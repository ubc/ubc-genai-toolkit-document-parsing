import { ToolkitError } from 'ubc-genai-toolkit-core';
import type { DocumentParsingLimits } from './types';

/**
 * Error indicating that the input file type is not supported by the module.
 */
export class UnsupportedFileTypeError extends ToolkitError {
	constructor(detectedType: string | undefined, filePath: string, details?: any) {
		super(
			`Unsupported file type ('${detectedType || 'unknown'}') for file: ${filePath}`,
			415, // HTTP 415 Unsupported Media Type
			details
		);
	}
}

/**
 * Generic error during the parsing process (e.g., file access issues, library errors).
 */
export class ParsingError extends ToolkitError {
	constructor(message: string, filePath: string, details?: any) {
		super(`Parsing error for file ${filePath}: ${message}`, 500, details);
	}
}

/**
 * The document is larger than one of the configured
 * {@link DocumentParsingLimits}. It extends {@link ParsingError}, with code
 * 413 (Payload Too Large).
 */
export class DocumentLimitError extends ParsingError {
	/** Which limit was exceeded. */
	readonly limit: keyof DocumentParsingLimits;
	/** The configured value of that limit. */
	readonly limitValue: number;
	/** The size found in the document, when known. */
	readonly actual?: number;

	constructor(
		limit: keyof DocumentParsingLimits,
		limitValue: number,
		actual: number | undefined,
		filePath: string,
		description: string
	) {
		const found = actual === undefined ? '' : ` (found ${actual.toLocaleString('en-US')})`;
		super(
			`${description} exceeds limits.${limit} = ${limitValue.toLocaleString('en-US')}${found}. Raise limits.${limit} to parse it.`,
			filePath,
			{ limit, limitValue, actual }
		);
		this.code = 413;
		this.limit = limit;
		this.limitValue = limitValue;
		this.actual = actual;
	}
}
