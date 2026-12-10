"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.DEFAULT_DOCUMENT_PARSING_LIMITS = void 0;
exports.resolveLimits = resolveLimits;
const MB = 1024 * 1024;
/**
 * Default size limits. They are set well above what real course documents
 * reach, so that only extreme files are refused.
 */
exports.DEFAULT_DOCUMENT_PARSING_LIMITS = Object.freeze({
    maxInputBytes: 100 * MB,
    maxZipEntries: 10000,
    maxZipEntryBytes: 100 * MB,
    maxZipTotalBytes: 500 * MB,
    maxPages: 2000,
    maxDocxParagraphs: 50000,
    maxHtmlNestingDepth: 1000,
    maxImagePixels: 50000000,
    maxImageBytes: 20 * MB,
    maxImagesToDescribe: 200,
});
/**
 * Combines caller-supplied limits with the defaults. Values that are not
 * positive numbers (undefined, NaN, 0, negative) fall back to the default;
 * `Infinity` turns a limit off.
 */
function resolveLimits(overrides) {
    const limits = { ...exports.DEFAULT_DOCUMENT_PARSING_LIMITS };
    if (!overrides) {
        return limits;
    }
    for (const key of Object.keys(exports.DEFAULT_DOCUMENT_PARSING_LIMITS)) {
        const value = overrides[key];
        if (typeof value === 'number' && value > 0) {
            limits[key] = value;
        }
    }
    return limits;
}
//# sourceMappingURL=limits.js.map