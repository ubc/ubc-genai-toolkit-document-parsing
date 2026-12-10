/**
 * Small readers for the parts of Office Open XML that the PPTX parser needs.
 *
 * Each function walks the string once with `indexOf`, so the cost grows
 * linearly with the size of the XML, including for malformed files (for
 * example, an opening tag that is never closed).
 */
/**
 * Text of each `<a:p>` paragraph, with its `<a:t>` runs joined. Entities are
 * left encoded for the caller to decode. Matches the previous regex-based
 * behaviour: a paragraph runs from its opening tag to the next `</a:p>`.
 */
export declare function readParagraphRuns(xml: string): string[][];
/** Reads a double-quoted attribute value from a single tag's text. */
export declare function readAttribute(tag: string, name: string): string | undefined;
/** Each `<Relationship ...>` element as {id, type, target}; elements missing any of the three are skipped. */
export declare function readRelationships(relsXml: string): Array<{
    id: string;
    type: string;
    target: string;
}>;
/**
 * The `r:id` of each `<p:sldId>` in presentation.xml, in document order.
 *
 * Same results as the expression `<p:sldId\b[^>]*\br:id="([^"]+)"`: within a
 * tag (up to its first `>`), the last `r:id="` that has a non-empty value
 * closed by a quote wins.
 */
export declare function readSlideIds(presentationXml: string): string[];
/** Each non-empty `r:embed="..."` value, in document order. */
export declare function readEmbedIds(xml: string): string[];
/** Counts `<w:p>` paragraph elements (not `<w:pPr>` and other `w:p…` elements) in DOCX document XML. */
export declare function countDocxParagraphs(xml: string): number;
//# sourceMappingURL=ooxml.d.ts.map