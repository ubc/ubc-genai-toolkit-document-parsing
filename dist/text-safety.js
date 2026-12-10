"use strict";
var __importDefault = (this && this.__importDefault) || function (mod) {
    return (mod && mod.__esModule) ? mod : { "default": mod };
};
Object.defineProperty(exports, "__esModule", { value: true });
exports.compactMarkdownForText = compactMarkdownForText;
exports.markdownToPlainText = markdownToPlainText;
exports.estimateHtmlNestingDepth = estimateHtmlNestingDepth;
exports.urlScheme = urlScheme;
exports.isAllowedLinkHref = isAllowedLinkHref;
exports.isAllowedImageSrc = isAllowedImageSrc;
exports.escapeAngleBrackets = escapeAngleBrackets;
exports.escapePlainTextForMarkdown = escapePlainTextForMarkdown;
const markdown_to_text_1 = __importDefault(require("markdown-to-text"));
/**
 * Whitespace runs at least this long are shortened before plain-text
 * conversion. `markdown-to-text` slows down sharply on long runs of
 * whitespace, and shorter runs are cheap.
 */
const LONG_WHITESPACE_RUN = 8;
/** `#` runs at least this long are shortened to six (the deepest Markdown heading). */
const LONG_HASH_RUN = 16;
function isWhitespace(code) {
    // Matches JavaScript's `\s`.
    return ((code >= 0x09 && code <= 0x0d) ||
        code === 0x20 ||
        code === 0xa0 ||
        code === 0x1680 ||
        (code >= 0x2000 && code <= 0x200a) ||
        code === 0x2028 ||
        code === 0x2029 ||
        code === 0x202f ||
        code === 0x205f ||
        code === 0x3000 ||
        code === 0xfeff);
}
/**
 * Shortens long whitespace runs and long `#` runs in Markdown in a single
 * pass. A long whitespace run becomes a blank line if it held two or more
 * line breaks, a line break if it held one, and a space otherwise. Shorter
 * runs are left exactly as they are.
 */
function compactMarkdownForText(markdown) {
    const parts = [];
    let copyFrom = 0;
    let i = 0;
    const n = markdown.length;
    while (i < n) {
        const code = markdown.charCodeAt(i);
        if (isWhitespace(code)) {
            let j = i;
            let newlines = 0;
            while (j < n && isWhitespace(markdown.charCodeAt(j))) {
                if (markdown.charCodeAt(j) === 0x0a) {
                    newlines++;
                }
                j++;
            }
            if (j - i >= LONG_WHITESPACE_RUN) {
                parts.push(markdown.slice(copyFrom, i), newlines >= 2 ? '\n\n' : newlines === 1 ? '\n' : ' ');
                copyFrom = j;
            }
            i = j;
        }
        else if (code === 0x23 /* # */) {
            let j = i;
            while (j < n && markdown.charCodeAt(j) === 0x23) {
                j++;
            }
            if (j - i >= LONG_HASH_RUN) {
                parts.push(markdown.slice(copyFrom, i), '######');
                copyFrom = j;
            }
            i = j;
        }
        else {
            i++;
        }
    }
    if (copyFrom === 0) {
        return markdown;
    }
    parts.push(markdown.slice(copyFrom));
    return parts.join('');
}
/** Converts Markdown to plain text, shortening long whitespace and `#` runs first. */
function markdownToPlainText(markdown) {
    return (0, markdown_to_text_1.default)(compactMarkdownForText(markdown));
}
/** HTML elements that never have content, so they never add nesting. */
const VOID_ELEMENTS = new Set([
    'area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input', 'link', 'meta', 'param', 'source', 'track', 'wbr',
]);
/** Elements whose end tag may be left out; they are not counted, so unclosed ones don't inflate the depth. */
const OPTIONAL_END_ELEMENTS = new Set([
    'p', 'li', 'dt', 'dd', 'tr', 'td', 'th', 'thead', 'tbody', 'tfoot', 'option', 'optgroup', 'colgroup',
    'caption', 'rb', 'rt', 'rp', 'rtc', 'html', 'head', 'body',
]);
/** Elements whose content is raw text, skipped through to their end tag. */
const RAW_TEXT_ELEMENTS = new Set(['script', 'style', 'textarea', 'title', 'xmp', 'iframe', 'noembed', 'noframes', 'noscript', 'plaintext']);
/**
 * Estimates the deepest element nesting in an HTML string, in one pass.
 * Stops counting as soon as `stopAbove` is exceeded and returns that depth.
 */
function estimateHtmlNestingDepth(html, stopAbove = Infinity) {
    const lower = html.toLowerCase();
    let depth = 0;
    let maxDepth = 0;
    let pos = 0;
    const n = html.length;
    while (pos < n) {
        const lt = html.indexOf('<', pos);
        if (lt === -1) {
            break;
        }
        if (html.startsWith('<!--', lt)) {
            const end = html.indexOf('-->', lt + 4);
            if (end === -1)
                break;
            pos = end + 3;
            continue;
        }
        const next = html[lt + 1];
        if (next === '!' || next === '?') {
            const end = html.indexOf('>', lt + 2);
            if (end === -1)
                break;
            pos = end + 1;
            continue;
        }
        if (next === '/') {
            const end = html.indexOf('>', lt + 2);
            if (end === -1)
                break;
            const name = lower.slice(lt + 2, end).trim().split(/[\s/]/)[0];
            if (!VOID_ELEMENTS.has(name) && !OPTIONAL_END_ELEMENTS.has(name) && depth > 0) {
                depth--;
            }
            pos = end + 1;
            continue;
        }
        if (!next || !/[A-Za-z]/.test(next)) {
            pos = lt + 1;
            continue;
        }
        const end = html.indexOf('>', lt + 1);
        if (end === -1)
            break;
        let nameEnd = lt + 1;
        while (nameEnd < end && /[A-Za-z0-9-]/.test(html[nameEnd]))
            nameEnd++;
        const name = lower.slice(lt + 1, nameEnd);
        const selfClosing = html[end - 1] === '/';
        pos = end + 1;
        if (RAW_TEXT_ELEMENTS.has(name)) {
            const close = lower.indexOf(`</${name}`, pos);
            if (close === -1)
                break;
            pos = close;
            continue;
        }
        if (selfClosing || VOID_ELEMENTS.has(name) || OPTIONAL_END_ELEMENTS.has(name)) {
            continue;
        }
        depth++;
        if (depth > maxDepth) {
            maxDepth = depth;
            if (maxDepth > stopAbove) {
                return maxDepth;
            }
        }
    }
    return maxDepth;
}
/** Link schemes kept in Markdown output. Links without a scheme (relative paths, `#anchors`) are always kept. */
const ALLOWED_LINK_SCHEMES = new Set(['http', 'https', 'mailto', 'tel']);
/** Image source schemes kept in Markdown output. `data:` is kept only for images. */
const ALLOWED_IMAGE_SCHEMES = new Set(['http', 'https']);
/** The lower-cased scheme of a URL, ignoring the control characters and spaces browsers skip; undefined when there is none. */
function urlScheme(url) {
    // eslint-disable-next-line no-control-regex
    const compact = url.replace(/[\u0000- \u007f]+/g, '');
    const match = /^([A-Za-z][A-Za-z0-9+.-]*):/.exec(compact);
    return match ? match[1].toLowerCase() : undefined;
}
/** Whether a link `href` should be kept in Markdown output. */
function isAllowedLinkHref(href) {
    const scheme = urlScheme(href);
    return scheme === undefined || ALLOWED_LINK_SCHEMES.has(scheme);
}
/** Whether an image `src` should be kept in Markdown output. `extraPrefixes` are always allowed. */
function isAllowedImageSrc(src, extraPrefixes = []) {
    if (extraPrefixes.some((prefix) => src.startsWith(prefix))) {
        return true;
    }
    const scheme = urlScheme(src);
    if (scheme === undefined || ALLOWED_IMAGE_SCHEMES.has(scheme)) {
        return true;
    }
    // eslint-disable-next-line no-control-regex
    return scheme === 'data' && /^data:image\//i.test(src.replace(/[\u0000- \u007f]+/g, ''));
}
/** Backslash-escapes `<` so a Markdown renderer shows it literally. */
function escapeAngleBrackets(text) {
    return text.replace(/</g, '\\<');
}
/** Backslash-escapes `\`, `<`, `[` and `]` in plain text placed into Markdown. */
function escapePlainTextForMarkdown(text) {
    return text.replace(/[\\<[\]]/g, (ch) => `\\${ch}`);
}
//# sourceMappingURL=text-safety.js.map