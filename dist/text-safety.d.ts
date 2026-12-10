/**
 * Shortens long whitespace runs and long `#` runs in Markdown in a single
 * pass. A long whitespace run becomes a blank line if it held two or more
 * line breaks, a line break if it held one, and a space otherwise. Shorter
 * runs are left exactly as they are.
 */
export declare function compactMarkdownForText(markdown: string): string;
/** Converts Markdown to plain text, shortening long whitespace and `#` runs first. */
export declare function markdownToPlainText(markdown: string): string;
/**
 * Estimates the deepest element nesting in an HTML string, in one pass.
 * Stops counting as soon as `stopAbove` is exceeded and returns that depth.
 */
export declare function estimateHtmlNestingDepth(html: string, stopAbove?: number): number;
/** The lower-cased scheme of a URL, ignoring the control characters and spaces browsers skip; undefined when there is none. */
export declare function urlScheme(url: string): string | undefined;
/** Whether a link `href` should be kept in Markdown output. */
export declare function isAllowedLinkHref(href: string): boolean;
/** Whether an image `src` should be kept in Markdown output. `extraPrefixes` are always allowed. */
export declare function isAllowedImageSrc(src: string, extraPrefixes?: string[]): boolean;
/** Backslash-escapes `<` so a Markdown renderer shows it literally. */
export declare function escapeAngleBrackets(text: string): string;
/** Backslash-escapes `\`, `<`, `[` and `]` in plain text placed into Markdown. */
export declare function escapePlainTextForMarkdown(text: string): string;
//# sourceMappingURL=text-safety.d.ts.map