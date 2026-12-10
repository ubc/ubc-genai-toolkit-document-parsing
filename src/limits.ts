import type { DocumentParsingLimits } from './types';

const MB = 1024 * 1024;

/**
 * Default size limits. They are set well above what real course documents
 * reach, so that only extreme files are refused.
 */
export const DEFAULT_DOCUMENT_PARSING_LIMITS: Readonly<DocumentParsingLimits> = Object.freeze({
	maxInputBytes: 100 * MB,
	maxZipEntries: 10_000,
	maxZipEntryBytes: 100 * MB,
	maxZipTotalBytes: 500 * MB,
	maxPages: 2_000,
	maxDocxParagraphs: 50_000,
	maxHtmlNestingDepth: 1_000,
	maxImagePixels: 50_000_000,
	maxImageBytes: 20 * MB,
	maxImagesToDescribe: 200,
});

/**
 * Combines caller-supplied limits with the defaults. Values that are not
 * positive numbers (undefined, NaN, 0, negative) fall back to the default;
 * `Infinity` turns a limit off.
 */
export function resolveLimits(
	overrides: Partial<DocumentParsingLimits> | undefined
): DocumentParsingLimits {
	const limits: DocumentParsingLimits = { ...DEFAULT_DOCUMENT_PARSING_LIMITS };
	if (!overrides) {
		return limits;
	}
	for (const key of Object.keys(DEFAULT_DOCUMENT_PARSING_LIMITS) as Array<keyof DocumentParsingLimits>) {
		const value = overrides[key];
		if (typeof value === 'number' && value > 0) {
			limits[key] = value;
		}
	}
	return limits;
}
