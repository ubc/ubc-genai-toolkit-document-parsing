"use strict";
/**
 * Small readers for the parts of Office Open XML that the PPTX parser needs.
 *
 * Each function walks the string once with `indexOf`, so the cost grows
 * linearly with the size of the XML, including for malformed files (for
 * example, an opening tag that is never closed).
 */
Object.defineProperty(exports, "__esModule", { value: true });
exports.readParagraphRuns = readParagraphRuns;
exports.readAttribute = readAttribute;
exports.readRelationships = readRelationships;
exports.readSlideIds = readSlideIds;
exports.readEmbedIds = readEmbedIds;
exports.countDocxParagraphs = countDocxParagraphs;
/** True when `ch` is a character that ends an XML name (mirrors a regex `\b` after a name). */
function endsName(ch) {
    return ch === undefined || !/[A-Za-z0-9_]/.test(ch);
}
/** Finds the next `<name` tag start at or after `from` whose name ends right after `name`. */
function findTagStart(xml, name, from) {
    let pos = from;
    while (true) {
        const at = xml.indexOf(`<${name}`, pos);
        if (at === -1) {
            return -1;
        }
        if (endsName(xml[at + name.length + 1])) {
            return at;
        }
        pos = at + 1;
    }
}
/**
 * Text of each `<a:p>` paragraph, with its `<a:t>` runs joined. Entities are
 * left encoded for the caller to decode. Matches the previous regex-based
 * behaviour: a paragraph runs from its opening tag to the next `</a:p>`.
 */
function readParagraphRuns(xml) {
    const paragraphs = [];
    let pos = 0;
    while (true) {
        const open = findTagStart(xml, 'a:p', pos);
        if (open === -1) {
            break;
        }
        const openEnd = xml.indexOf('>', open);
        if (openEnd === -1) {
            break;
        }
        const close = xml.indexOf('</a:p>', openEnd + 1);
        if (close === -1) {
            break;
        }
        const runs = [];
        let runPos = openEnd + 1;
        while (true) {
            const runOpen = xml.indexOf('<a:t>', runPos);
            if (runOpen === -1 || runOpen >= close) {
                break;
            }
            const runClose = xml.indexOf('</a:t>', runOpen + 5);
            if (runClose === -1 || runClose > close) {
                break;
            }
            runs.push(xml.slice(runOpen + 5, runClose));
            runPos = runClose + 6;
        }
        paragraphs.push(runs);
        pos = close + 6;
    }
    return paragraphs;
}
/** Reads a double-quoted attribute value from a single tag's text. */
function readAttribute(tag, name) {
    let pos = 0;
    while (true) {
        const at = tag.indexOf(`${name}="`, pos);
        if (at === -1) {
            return undefined;
        }
        // The attribute name must start a word (mirrors a regex `\b` before it).
        if (at === 0 || endsName(tag[at - 1])) {
            const start = at + name.length + 2;
            const end = tag.indexOf('"', start);
            return end === -1 ? undefined : tag.slice(start, end);
        }
        pos = at + 1;
    }
}
/** Each `<Relationship ...>` element as {id, type, target}; elements missing any of the three are skipped. */
function readRelationships(relsXml) {
    const rels = [];
    let pos = 0;
    while (true) {
        const start = findTagStart(relsXml, 'Relationship', pos);
        if (start === -1) {
            break;
        }
        const end = relsXml.indexOf('>', start);
        if (end === -1) {
            break;
        }
        const tag = relsXml.slice(start, end + 1);
        const id = readAttribute(tag, 'Id');
        const type = readAttribute(tag, 'Type');
        const target = readAttribute(tag, 'Target');
        if (id && type && target) {
            rels.push({ id, type, target });
        }
        pos = end + 1;
    }
    return rels;
}
/** Index of the last element of a sorted array that is >= lo and < hi, or -1. */
function lastInRange(sorted, lo, hi) {
    let left = 0;
    let right = sorted.length - 1;
    let found = -1;
    while (left <= right) {
        const mid = (left + right) >> 1;
        if (sorted[mid] < hi) {
            found = mid;
            left = mid + 1;
        }
        else {
            right = mid - 1;
        }
    }
    return found !== -1 && sorted[found] >= lo ? found : -1;
}
/**
 * The `r:id` of each `<p:sldId>` in presentation.xml, in document order.
 *
 * Same results as the expression `<p:sldId\b[^>]*\br:id="([^"]+)"`: within a
 * tag (up to its first `>`), the last `r:id="` that has a non-empty value
 * closed by a quote wins.
 */
function readSlideIds(presentationXml) {
    const xml = presentationXml;
    // Every r:id=" that starts a word and has a non-empty, closed value: [position, value end].
    const candidates = [];
    const valueEnds = [];
    let pos = 0;
    while (true) {
        const at = xml.indexOf('r:id="', pos);
        if (at === -1)
            break;
        if (at === 0 || endsName(xml[at - 1])) {
            const close = xml.indexOf('"', at + 6);
            if (close === -1)
                break; // No later candidate can close either.
            if (close > at + 6) {
                candidates.push(at);
                valueEnds.push(close);
            }
        }
        pos = at + 1;
    }
    const ids = [];
    pos = 0;
    while (true) {
        const start = findTagStart(xml, 'p:sldId', pos);
        if (start === -1)
            break;
        const gt = xml.indexOf('>', start);
        const tagEnd = gt === -1 ? xml.length : gt;
        const index = lastInRange(candidates, start + 9, tagEnd);
        if (index === -1) {
            pos = start + 1;
            continue;
        }
        ids.push(xml.slice(candidates[index] + 6, valueEnds[index]));
        pos = valueEnds[index] + 1;
    }
    return ids;
}
/** Each non-empty `r:embed="..."` value, in document order. */
function readEmbedIds(xml) {
    const ids = [];
    let pos = 0;
    while (true) {
        const at = xml.indexOf('r:embed="', pos);
        if (at === -1) {
            break;
        }
        const start = at + 9;
        const end = xml.indexOf('"', start);
        if (end === -1) {
            break;
        }
        if (end > start) {
            ids.push(xml.slice(start, end));
        }
        pos = end + 1;
    }
    return ids;
}
/** Counts `<w:p>` paragraph elements (not `<w:pPr>` and other `w:p…` elements) in DOCX document XML. */
function countDocxParagraphs(xml) {
    let count = 0;
    let pos = 0;
    while (true) {
        const at = findTagStart(xml, 'w:p', pos);
        if (at === -1) {
            return count;
        }
        count++;
        pos = at + 4;
    }
}
//# sourceMappingURL=ooxml.js.map