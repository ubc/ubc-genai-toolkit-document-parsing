// Builders for small DOCX, PPTX and PDF files used by the tests. Plain CommonJS so the same
// builders can also be run from a one-off Node script.
const zlib = require('zlib');
const JSZip = require('jszip');

// Small real image files, so image sniffing sees genuine image bytes.
const { PNG } = require('pngjs');
function makePng(width, height, seed = 0) {
	const png = new PNG({ width, height });
	for (let i = 0; i < png.data.length; i += 4) {
		png.data[i] = (i + seed) % 256;
		png.data[i + 1] = (seed * 7) % 256;
		png.data[i + 2] = 200;
		png.data[i + 3] = 255;
	}
	return PNG.sync.write(png);
}
const PNG_2x2 = makePng(2, 2);
// Minimal JPEG header + end marker: enough for content sniffing (not decoded by the parser).
const JPEG_1x1 = Buffer.from('ffd8ffe000104a46494600010100000100010000ffd9', 'hex');

/** Returns a PNG that differs from PNG_2x2 only in a trailing comment byte, so it hashes differently. */
function uniquePng(n) {
	return makePng(2, 2, n + 1);
}

const CT_DOCX = `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
const RELS_DOCX = `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
const DOCX_NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';

/** A DOCX paragraph with plain text (XML-escaped). */
function docxParagraph(text, style) {
	const esc = String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
	const pPr = style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : '';
	return `<w:p>${pPr}<w:r><w:t xml:space="preserve">${esc}</w:t></w:r></w:p>`;
}

/** An inline DOCX image referencing relationship `relId`. */
function docxImage(relId, name = 'Picture') {
	return `<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="${name}" descr="${name}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="${relId}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
}

/**
 * Builds a DOCX buffer.
 * @param {string} body - inner XML of <w:body>
 * @param {object} [opts] - { rels: string (document.xml.rels inner XML), files: {path: Buffer|string}, contentTypes: string }
 */
async function buildDocx(body, opts = {}) {
	const z = new JSZip();
	z.file('[Content_Types].xml', opts.contentTypes || CT_DOCX);
	z.file('_rels/.rels', RELS_DOCX);
	z.file(
		'word/document.xml',
		`<?xml version="1.0" encoding="UTF-8"?><w:document ${DOCX_NS}><w:body>${body}</w:body></w:document>`
	);
	z.file(
		'word/_rels/document.xml.rels',
		`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${opts.rels || ''}</Relationships>`
	);
	for (const [k, v] of Object.entries(opts.files || {})) z.file(k, v);
	return z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 9 } });
}

const CT_PPTX = `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>`;
const REL_SLIDE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
const REL_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const REL_NOTES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide';

function xmlEscape(text) {
	return String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/** Slide XML with one shape per paragraph group; each paragraph may have several runs. */
function slideXml(paragraphs, imageRelIds = []) {
	const ps = paragraphs
		.map((p) => {
			const runs = (Array.isArray(p) ? p : [p])
				.map((r) => `<a:r><a:rPr lang="en-US" dirty="0"/><a:t>${xmlEscape(r)}</a:t></a:r>`)
				.join('');
			return `<a:p><a:pPr lvl="0"/>${runs}</a:p>`;
		})
		.join('');
	const pics = imageRelIds
		.map((id, i) => `<p:pic><p:nvPicPr><p:cNvPr id="${10 + i}" name="Picture ${i}"/></p:nvPicPr><p:blipFill><a:blip r:embed="${id}"/></p:blipFill></p:pic>`)
		.join('');
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:bodyPr/><a:lstStyle/>${ps}</p:txBody></p:sp>${pics}</p:spTree></p:cSld></p:sld>`;
}

/**
 * Builds a PPTX buffer.
 * @param {Array<{paragraphs: Array<string|string[]>, notes?: string[], images?: Array<{name: string, data: Buffer}>, rawXml?: string}>} slides
 * @param {object} [opts] - { order: number[] (display order of slide indexes), files: {path: Buffer|string}, rawPresentationRels: string, rawPresentation: string }
 */
async function buildPptx(slides, opts = {}) {
	const z = new JSZip();
	z.file('[Content_Types].xml', CT_PPTX);
	z.file(
		'_rels/.rels',
		`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`
	);
	const order = opts.order || slides.map((_, i) => i);
	z.file(
		'ppt/presentation.xml',
		opts.rawPresentation ||
			`<?xml version="1.0"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst>${order
				.map((i, n) => `<p:sldId id="${256 + n}" r:id="rId${i + 1}"/>`)
				.join('')}</p:sldIdLst></p:presentation>`
	);
	z.file(
		'ppt/_rels/presentation.xml.rels',
		opts.rawPresentationRels ||
			`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${slides
				.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL_SLIDE}" Target="slides/slide${i + 1}.xml"/>`)
				.join('')}</Relationships>`
	);
	slides.forEach((s, i) => {
		const n = i + 1;
		const images = s.images || [];
		const relIds = images.map((_, k) => `rIdImg${k + 1}`);
		z.file(`ppt/slides/slide${n}.xml`, s.rawXml || slideXml(s.paragraphs || [], relIds));
		const rels = images.map(
			(img, k) => `<Relationship Id="rIdImg${k + 1}" Type="${REL_IMAGE}" Target="../media/${img.name}"/>`
		);
		images.forEach((img) => z.file(`ppt/media/${img.name}`, img.data));
		if (s.notes) {
			rels.push(`<Relationship Id="rIdNotes" Type="${REL_NOTES}" Target="../notesSlides/notesSlide${n}.xml"/>`);
			z.file(`ppt/notesSlides/notesSlide${n}.xml`, slideXml(s.notes));
		}
		if (rels.length) {
			z.file(
				`ppt/slides/_rels/slide${n}.xml.rels`,
				`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`
			);
		}
	});
	for (const [k, v] of Object.entries(opts.files || {})) z.file(k, v);
	return z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 9 } });
}

// --- Minimal PDF writer ---------------------------------------------------------------

/** Assembles PDF objects (1-indexed; object 1 must be the catalog) into a PDF buffer with an xref table. */
function buildPdf(objs) {
	const parts = [Buffer.from('%PDF-1.7\n%\xe2\xe3\xcf\xd3\n', 'latin1')];
	const offsets = [];
	let len = parts[0].length;
	objs.forEach((o, i) => {
		const b = Buffer.concat([
			Buffer.from(`${i + 1} 0 obj\n`),
			Buffer.isBuffer(o) ? o : Buffer.from(o, 'latin1'),
			Buffer.from('\nendobj\n'),
		]);
		offsets.push(len);
		len += b.length;
		parts.push(b);
	});
	let xref = `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n` + offsets.map((o) => String(o).padStart(10, '0') + ' 00000 n \n').join('');
	xref += `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${len}\n%%EOF\n`;
	parts.push(Buffer.from(xref));
	return Buffer.concat(parts);
}

function pdfStream(dict, data, compress = true) {
	const d = compress ? zlib.deflateSync(data, { level: 9 }) : data;
	return Buffer.concat([
		Buffer.from(`<< ${dict} ${compress ? '/Filter /FlateDecode' : ''} /Length ${d.length} >>\nstream\n`),
		d,
		Buffer.from('\nendstream'),
	]);
}

/**
 * A text PDF. `pages` is an array of { lines: string[], image?: boolean }. When `sharedImage` is set,
 * every page that asks for an image paints the SAME image XObject (like a logo on every page).
 */
function buildTextPdf(pages, { sharedImage = false, imageSize = 64 } = {}) {
	// Objects: 1 catalog, 2 pages, 3 font, 4 shared image (optional), then per page: page + content (+ own image).
	const objs = [];
	objs[0] = '<< /Type /Catalog /Pages 2 0 R >>';
	objs[2] = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>';
	const rgb = Buffer.alloc(imageSize * imageSize * 3);
	for (let i = 0; i < rgb.length; i += 3) {
		rgb[i] = (i / 3) % 256;
		rgb[i + 1] = 128;
		rgb[i + 2] = 200;
	}
	const imgDict = `/Type /XObject /Subtype /Image /Width ${imageSize} /Height ${imageSize} /ColorSpace /DeviceRGB /BitsPerComponent 8`;
	let next = 4;
	let sharedRef;
	if (sharedImage) {
		objs[3] = pdfStream(imgDict, rgb);
		sharedRef = 4;
		next = 5;
	} else {
		objs[3] = '<< >>'; // placeholder so numbering is fixed
		next = 5;
	}
	const kids = [];
	pages.forEach((p, idx) => {
		const pageNo = next++;
		const contentNo = next++;
		let imgRef;
		if (p.image) {
			if (sharedImage) {
				imgRef = sharedRef;
			} else {
				imgRef = next++;
				const own = Buffer.from(rgb);
				own[0] = idx; // make each page's image distinct
				objs[imgRef - 1] = pdfStream(imgDict, own);
			}
		}
		const lines = p.lines
			.map((l, i) => `BT /F1 12 Tf 72 ${720 - i * 18} Td (${String(l).replace(/([()\\])/g, '\\$1')}) Tj ET`)
			.join('\n');
		const paint = imgRef ? `\nq 200 0 0 200 72 300 cm /Im1 Do Q` : '';
		objs[contentNo - 1] = pdfStream('', Buffer.from(lines + paint, 'latin1'));
		const res = `/Font << /F1 3 0 R >>${imgRef ? ` /XObject << /Im1 ${imgRef} 0 R >>` : ''}`;
		objs[pageNo - 1] = `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << ${res} >> /Contents ${contentNo} 0 R >>`;
		kids.push(`${pageNo} 0 R`);
	});
	objs[1] = `<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${kids.length} >>`;
	for (let i = 0; i < objs.length; i++) if (objs[i] === undefined) objs[i] = '<< >>';
	return buildPdf(objs);
}

/** A PDF whose page tree lists the same page object `count` times. */
function buildRepeatedPagePdf(count) {
	const objs = [
		'<< /Type /Catalog /Pages 2 0 R >>',
		`<< /Type /Pages /Kids [${Array(count).fill('3 0 R').join(' ')}] /Count ${count} >>`,
		'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>',
		'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
		pdfStream('', Buffer.from('BT /F1 12 Tf 72 720 Td (Repeated page) Tj ET')),
	];
	return buildPdf(objs);
}

/** A one-page PDF with a single image XObject of the given size (bits per component 1, grayscale). */
function buildLargeImagePdf(width, height) {
	const rowBytes = Math.ceil(width / 8);
	const data = Buffer.alloc(rowBytes * height, 0xaa);
	const objs = [
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
		'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /XObject << /Im1 4 0 R >> >> /Contents 5 0 R >>',
		pdfStream(`/Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceGray /BitsPerComponent 1`, data),
		pdfStream('', Buffer.from('q 500 0 0 500 50 50 cm /Im1 Do Q')),
	];
	return buildPdf(objs);
}

module.exports = {
	makePng,
	PNG_2x2,
	JPEG_1x1,
	uniquePng,
	docxParagraph,
	docxImage,
	buildDocx,
	slideXml,
	buildPptx,
	buildPdf,
	pdfStream,
	buildTextPdf,
	buildRepeatedPagePdf,
	buildLargeImagePdf,
	xmlEscape,
};
