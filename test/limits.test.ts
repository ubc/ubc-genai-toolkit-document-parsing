/**
 * Size limits: oversized documents are refused quickly with a DocumentLimitError, oversized images are
 * skipped, and the defaults leave ordinary documents alone.
 */
import fs from 'fs';
import os from 'os';
import path from 'path';
import { describe, it, expect, vi } from 'vitest';
import { resolveLimits } from '../src/limits';
import { estimateHtmlNestingDepth } from '../src/text-safety';
import { DocumentParsingModule, DocumentLimitError, ParsingError, DEFAULT_DOCUMENT_PARSING_LIMITS } from './helpers/parser';
// eslint-disable-next-line @typescript-eslint/no-var-requires
const f = require('./helpers/fixtures.cjs');

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'docparse-limits-'));
const write = (name: string, data: Buffer | string) => {
	const filePath = path.join(dir, name);
	fs.writeFileSync(filePath, data);
	return filePath;
};

async function expectLimit(promise: Promise<unknown>, limit: string) {
	const error = await promise.then(
		() => undefined,
		(e) => e
	);
	expect(error, `expected ${limit} to be exceeded`).toBeInstanceOf(DocumentLimitError);
	expect(error).toBeInstanceOf(ParsingError);
	expect(error.code).toBe(413);
	expect(error.limit).toBe(limit);
	return error;
}

describe('resolveLimits', () => {
	it('uses the defaults for anything not given or not a positive number', () => {
		expect(resolveLimits(undefined)).toEqual(DEFAULT_DOCUMENT_PARSING_LIMITS);
		const limits = resolveLimits({ maxPages: 10, maxInputBytes: 0, maxZipEntries: -1, maxDocxParagraphs: NaN, maxImageBytes: Infinity });
		expect(limits.maxPages).toBe(10);
		expect(limits.maxInputBytes).toBe(DEFAULT_DOCUMENT_PARSING_LIMITS.maxInputBytes);
		expect(limits.maxZipEntries).toBe(DEFAULT_DOCUMENT_PARSING_LIMITS.maxZipEntries);
		expect(limits.maxDocxParagraphs).toBe(DEFAULT_DOCUMENT_PARSING_LIMITS.maxDocxParagraphs);
		expect(limits.maxImageBytes).toBe(Infinity);
	});
});

describe('document limits', () => {
	it('maxInputBytes', async () => {
		const filePath = write('big.md', 'x'.repeat(5000));
		const error = await expectLimit(
			new DocumentParsingModule({ limits: { maxInputBytes: 1000 } }).parse({ filePath }, 'markdown'),
			'maxInputBytes'
		);
		expect(error.actual).toBe(5000);
		expect(error.message).toContain('limits.maxInputBytes');
	});

	it('maxDocxParagraphs, including a very large compressed paragraph count, refused quickly', async () => {
		const small = write('paras.docx', await f.buildDocx(f.docxParagraph('x').repeat(101)));
		await expectLimit(
			new DocumentParsingModule({ limits: { maxDocxParagraphs: 100 } }).parse({ filePath: small }, 'markdown'),
			'maxDocxParagraphs'
		);
		const huge = write('huge.docx', await f.buildDocx('<w:p><w:r><w:t>x</w:t></w:r></w:p>'.repeat(1_500_000)));
		expect(fs.statSync(huge).size).toBeLessThan(300_000);
		const start = Date.now();
		await expectLimit(new DocumentParsingModule().parse({ filePath: huge }, 'markdown'), 'maxDocxParagraphs');
		expect(Date.now() - start).toBeLessThan(10_000);
	}, 60_000);

	it('maxZipEntries', async () => {
		const files: Record<string, string> = {};
		for (let i = 0; i < 50; i++) files[`extra/file${i}.txt`] = 'x';
		const filePath = write('entries.docx', await f.buildDocx(f.docxParagraph('hi'), { files }));
		await expectLimit(
			new DocumentParsingModule({ limits: { maxZipEntries: 20 } }).parse({ filePath }, 'markdown'),
			'maxZipEntries'
		);
	});

	it('maxZipEntryBytes and maxZipTotalBytes', async () => {
		const pptx = write('bigslide.pptx', await f.buildPptx([{ rawXml: '<p:sld>' + ' '.repeat(2_000_000) + '</p:sld>' }]));
		await expectLimit(
			new DocumentParsingModule({ limits: { maxZipEntryBytes: 1_000_000 } }).parse({ filePath: pptx }, 'markdown'),
			'maxZipEntryBytes'
		);
		await expectLimit(
			new DocumentParsingModule({ limits: { maxZipTotalBytes: 1_000_000 } }).parse({ filePath: pptx }, 'markdown'),
			'maxZipTotalBytes'
		);
	});

	it('maxPages for PPTX slides', async () => {
		const filePath = write('slides.pptx', await f.buildPptx(Array.from({ length: 6 }, (_, i) => ({ paragraphs: [`Slide ${i}`] }))));
		await expectLimit(new DocumentParsingModule({ limits: { maxPages: 5 } }).parse({ filePath }, 'markdown'), 'maxPages');
		const ok = await new DocumentParsingModule({ limits: { maxPages: 6 } }).parse({ filePath }, 'markdown');
		expect(ok.content).toContain('Slide 5');
	});

	it('maxPages for PDF, including a page tree that repeats one page 10,000 times', async () => {
		const three = write('three.pdf', f.buildTextPdf([{ lines: ['a'] }, { lines: ['b'] }, { lines: ['c'] }]));
		await expectLimit(new DocumentParsingModule({ limits: { maxPages: 2 } }).parse({ filePath: three }, 'markdown'), 'maxPages');
		const repeated = write('repeated.pdf', f.buildRepeatedPagePdf(10_000));
		const start = Date.now();
		const error = await expectLimit(new DocumentParsingModule().parse({ filePath: repeated }, 'markdown'), 'maxPages');
		expect(error.actual).toBe(10_000);
		expect(Date.now() - start).toBeLessThan(5_000);
	}, 30_000);

	it('maxHtmlNestingDepth refuses very deep nesting quickly', async () => {
		const deep = write('deep.html', '<html><body>' + '<div>'.repeat(50_000) + 'x' + '</div>'.repeat(50_000) + '</body></html>');
		const start = Date.now();
		await expectLimit(new DocumentParsingModule().parse({ filePath: deep }, 'markdown'), 'maxHtmlNestingDepth');
		expect(Date.now() - start).toBeLessThan(2_000);
		const shallow = write('shallow.html', '<html><body>' + '<div>'.repeat(200) + 'deep text' + '</div>'.repeat(200) + '</body></html>');
		expect((await new DocumentParsingModule().parse({ filePath: shallow }, 'markdown')).content).toContain('deep text');
	});
});

describe('estimateHtmlNestingDepth', () => {
	it('counts element nesting, ignoring void elements, optional end tags, comments and raw text', () => {
		expect(estimateHtmlNestingDepth('<div><div><span>x</span></div></div>')).toBe(3);
		expect(estimateHtmlNestingDepth('<p>a<p>b<p>c<br><img src=x><hr/>')).toBe(0);
		expect(estimateHtmlNestingDepth('<ul>' + '<li>item'.repeat(5000) + '</ul>')).toBe(1);
		expect(estimateHtmlNestingDepth('<!-- <div><div> --><script>if (a<b) { "<div>" }</script><div></div>')).toBe(1);
		expect(estimateHtmlNestingDepth('<DIV><Div>x</div></DIV>')).toBe(2);
	});

	it('runs in linear time', () => {
		const start = Date.now();
		estimateHtmlNestingDepth('<div '.repeat(200_000));
		estimateHtmlNestingDepth('<'.repeat(200_000));
		estimateHtmlNestingDepth('<script>'.repeat(50_000));
		expect(Date.now() - start).toBeLessThan(1000);
	});
});

describe('image limits', () => {
	it('describes at most maxImagesToDescribe distinct images', async () => {
		const images = Array.from({ length: 10 }, (_, i) => ({ name: `img${i}.png`, data: f.uniquePng(i) }));
		const filePath = write('many-images.pptx', await f.buildPptx([{ paragraphs: ['Images'], images }]));
		const describer = vi.fn(async () => 'an image');
		await new DocumentParsingModule({ imageDescriber: describer, limits: { maxImagesToDescribe: 3 } }).parse({ filePath }, 'markdown');
		expect(describer).toHaveBeenCalledTimes(3);
	});

	it('skips images larger than maxImageBytes, and files that are not images', async () => {
		const big = f.makePng(300, 300, 5);
		const filePath = write(
			'image-checks.pptx',
			await f.buildPptx([
				{
					paragraphs: ['Images'],
					images: [
						{ name: 'small.png', data: f.uniquePng(1) },
						{ name: 'big.png', data: big },
						{ name: 'fake.png', data: Buffer.from('this is not an image') },
						{ name: 'really-jpeg.png', data: f.JPEG_1x1 },
					],
				},
			])
		);
		const seen: Array<{ fileName?: string; mimeType: string }> = [];
		await new DocumentParsingModule({
			imageDescriber: async (img) => {
				seen.push({ fileName: img.fileName, mimeType: img.mimeType });
				return 'described';
			},
			limits: { maxImageBytes: big.length - 1 },
		}).parse({ filePath }, 'markdown');
		expect(seen).toEqual([
			{ fileName: 'small.png', mimeType: 'image/png' },
			{ fileName: 'really-jpeg.png', mimeType: 'image/jpeg' },
		]);
	});

	it('skips PDF images over maxImagePixels without failing the parse', async () => {
		const filePath = write('huge-image.pdf', f.buildLargeImagePdf(16_000, 16_000));
		const describer = vi.fn(async () => 'described');
		const start = Date.now();
		const result = await new DocumentParsingModule({ imageDescriber: describer }).parse({ filePath }, 'markdown');
		expect(describer).not.toHaveBeenCalled();
		expect(result.content).not.toContain('described');
		expect(Date.now() - start).toBeLessThan(10_000);
	}, 30_000);
});
