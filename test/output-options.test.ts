/**
 * Markdown output: non-text elements are dropped, links with unexpected schemes keep only their text,
 * and the opt-in `escapeHtml` option escapes markup characters in document text.
 */
import fs from 'fs';
import os from 'os';
import path from 'path';
import { describe, it, expect } from 'vitest';
import { isAllowedImageSrc, isAllowedLinkHref, urlScheme } from '../src/text-safety';
import { DocumentParsingModule } from './helpers/parser';
// eslint-disable-next-line @typescript-eslint/no-var-requires
const f = require('./helpers/fixtures.cjs');

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'docparse-output-'));
const write = (name: string, data: Buffer | string) => {
	const filePath = path.join(dir, name);
	fs.writeFileSync(filePath, data);
	return filePath;
};

const HTML = `<html><head><style>body { color: red }</style><script>var secretValue = 1;</script></head><body>
<p>Visit <a href="https://example.com/a">the site</a>, <a href="/relative/page">a page</a>, <a href="#top">the top</a> or <a href="mailto:ta@example.com">email</a>.</p>
<p>Avoid <a href="javascript:alert(1)">this link</a>, <a href=" JaVa&#x09;Script:alert(2)">that link</a> and <a href="data:text/html,hi">a data link</a>.</p>
<p><img src="https://example.com/x.png" alt="remote"><img src="data:image/png;base64,iVBORw0KGgo=" alt="inline"><img src="javascript:alert(3)" alt="bad"></p>
<noscript>enable scripts</noscript><iframe src="https://example.com"></iframe>
<p>Text with &lt;b&gt;escaped markup&lt;/b&gt; in it.</p>
</body></html>`;

describe('URL scheme checks', () => {
	it('classifies link and image targets', () => {
		expect(urlScheme('HTTPS://x')).toBe('https');
		expect(urlScheme('java\tscript:x')).toBe('javascript');
		expect(urlScheme('/path')).toBeUndefined();
		expect(isAllowedLinkHref('https://x')).toBe(true);
		expect(isAllowedLinkHref('page.html#a')).toBe(true);
		expect(isAllowedLinkHref('tel:123')).toBe(true);
		expect(isAllowedLinkHref('javascript:x')).toBe(false);
		expect(isAllowedLinkHref('vbscript:x')).toBe(false);
		expect(isAllowedLinkHref('data:text/html,x')).toBe(false);
		expect(isAllowedImageSrc('data:image/png;base64,AAAA')).toBe(true);
		expect(isAllowedImageSrc('data:text/html,x')).toBe(false);
		expect(isAllowedImageSrc('docparse-image://3', ['docparse-image://'])).toBe(true);
	});
});

describe('HTML to Markdown', () => {
	it('drops non-text elements and unexpected link targets, keeping link text', async () => {
		const filePath = write('page.html', HTML);
		const { content } = await new DocumentParsingModule().parse({ filePath }, 'markdown');
		expect(content).not.toMatch(/color: red|secretValue|enable scripts/);
		expect(content).toContain('[the site](https://example.com/a)');
		expect(content).toContain('[a page](/relative/page)');
		expect(content).toContain('[the top](#top)');
		expect(content).toContain('[email](mailto:ta@example.com)');
		expect(content).toContain('Avoid this link, that link and a data link.');
		expect(content).not.toMatch(/javascript|data:text/i);
		expect(content).toContain('![remote](https://example.com/x.png)');
		expect(content).toContain('![inline](data:image/png;base64,iVBORw0KGgo=)');
		expect(content).not.toContain('![bad]');
	});

	it('by default writes escaped markup in text as raw characters (as before)', async () => {
		const filePath = write('escaped.html', HTML);
		const { content } = await new DocumentParsingModule().parse({ filePath }, 'markdown');
		expect(content).toContain('Text with <b>escaped markup</b> in it.');
	});

	it('with escapeHtml, escapes < in text', async () => {
		const filePath = write('escaped2.html', HTML);
		const { content } = await new DocumentParsingModule({ escapeHtml: true }).parse({ filePath }, 'markdown');
		expect(content).toContain('Text with \\<b>escaped markup\\</b> in it.');
	});
});

describe('DOCX to Markdown', () => {
	const HYPERLINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
	async function docx(name: string) {
		return write(
			name,
			await f.buildDocx(
				f.docxParagraph('Shown as <img src=x onerror=alert(1)> in the text.') +
					`<w:p><w:hyperlink r:id="rIdL1"><w:r><w:t>good link</w:t></w:r></w:hyperlink></w:p>` +
					`<w:p><w:hyperlink r:id="rIdL2"><w:r><w:t>odd link</w:t></w:r></w:hyperlink></w:p>`,
				{
					rels:
						`<Relationship Id="rIdL1" Type="${HYPERLINK}" Target="https://example.com" TargetMode="External"/>` +
						`<Relationship Id="rIdL2" Type="${HYPERLINK}" Target="javascript:alert(1)" TargetMode="External"/>`,
				}
			)
		);
	}

	it('keeps http(s) hyperlinks and reduces other schemes to their text', async () => {
		const { content } = await new DocumentParsingModule().parse({ filePath: await docx('links.docx') }, 'markdown');
		expect(content).toContain('[good link](https://example.com)');
		expect(content).toContain('odd link');
		expect(content).not.toContain('javascript');
	});

	it('escapes < in text only with escapeHtml', async () => {
		const filePath = await docx('text.docx');
		const plain = await new DocumentParsingModule().parse({ filePath }, 'markdown');
		expect(plain.content).toContain('Shown as <img src=x onerror=alert(1)> in the text.');
		const escaped = await new DocumentParsingModule({ escapeHtml: true }).parse({ filePath }, 'markdown');
		expect(escaped.content).toContain('Shown as \\<img src=x onerror=alert(1)> in the text.');
	});
});

describe('escapeHtml for PPTX, PDF, image descriptions and Markdown input', () => {
	it('PPTX slide text and notes', async () => {
		const filePath = write(
			'markup.pptx',
			await f.buildPptx([{ paragraphs: ['<b>bold</b> and [click](javascript:x) and C:\\path'], notes: ['note <i>x</i>'] }])
		);
		const plain = await new DocumentParsingModule().parse({ filePath }, 'markdown');
		expect(plain.content).toContain('<b>bold</b> and [click](javascript:x) and C:\\path');
		const escaped = await new DocumentParsingModule({ escapeHtml: true }).parse({ filePath }, 'markdown');
		expect(escaped.content).toContain('\\<b>bold\\</b> and \\[click\\](javascript:x) and C:\\\\path');
		expect(escaped.content).toContain('note \\<i>x\\</i>');
	});

	it('PDF text', async () => {
		const filePath = write('markup.pdf', f.buildTextPdf([{ lines: ['if a <b then c'] }]));
		const escaped = await new DocumentParsingModule({ escapeHtml: true }).parse({ filePath }, 'markdown');
		expect(escaped.content).toContain('a \\<b then c');
	}, 30_000);

	it('image descriptions', async () => {
		const filePath = write('img.pptx', await f.buildPptx([{ paragraphs: ['Slide'], images: [{ name: 'a.png', data: f.uniquePng(3) }] }]));
		const describer = async () => 'a chart <script>x</script>';
		const plain = await new DocumentParsingModule({ imageDescriber: describer }).parse({ filePath }, 'markdown');
		expect(plain.content).toContain('> [Image] a chart <script>x</script>');
		const escaped = await new DocumentParsingModule({ imageDescriber: describer, escapeHtml: true }).parse({ filePath }, 'markdown');
		expect(escaped.content).toContain('> [Image] a chart \\<script>x\\</script>');
	});

	it('leaves Markdown input unchanged', async () => {
		const md = '# Title\n\nSome <b>html</b> and [a link](https://x).';
		const filePath = write('input.md', md);
		const { content } = await new DocumentParsingModule({ escapeHtml: true }).parse({ filePath }, 'markdown');
		expect(content).toBe(md);
	});
});

describe('DOCX images linked from outside the document', () => {
	it('never reads the linked file, and raises no unhandled rejection', async () => {
		// A local file the document links to by relative path.
		fs.mkdirSync(path.join(dir, 'outside'), { recursive: true });
		fs.writeFileSync(path.join(dir, 'outside', 'canary.png'), f.uniquePng(77));
		const filePath = write(
			'external-image.docx',
			await f.buildDocx(
				f.docxParagraph('Before') +
					`<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="Linked"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:link="rIdExt"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>` +
					f.docxParagraph('After'),
				{
					rels: `<Relationship Id="rIdExt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="outside/canary.png" TargetMode="External"/>`,
				}
			)
		);
		const unhandled: unknown[] = [];
		const onUnhandled = (reason: unknown) => unhandled.push(reason);
		process.on('unhandledRejection', onUnhandled);
		try {
			const received: Buffer[] = [];
			const result = await new DocumentParsingModule({
				imageDescriber: async (img) => {
					received.push(img.data);
					return 'described';
				},
			}).parse({ filePath }, 'markdown');
			await new Promise((resolve) => setTimeout(resolve, 50));
			expect(result.content).toContain('Before');
			expect(result.content).toContain('After');
			expect(received.some((data) => data.equals(f.uniquePng(77)))).toBe(false);
			expect(unhandled).toEqual([]);
		} finally {
			process.off('unhandledRejection', onUnhandled);
		}
	});
});
