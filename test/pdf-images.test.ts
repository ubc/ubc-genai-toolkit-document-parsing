/**
 * PDF images used on several pages (a logo or header on every page) are described once and placed on
 * each page, and parsing completes.
 */
import fs from 'fs';
import os from 'os';
import path from 'path';
import { describe, it, expect, vi } from 'vitest';
import { DocumentParsingModule } from './helpers/parser';
// eslint-disable-next-line @typescript-eslint/no-var-requires
const f = require('./helpers/fixtures.cjs');

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'docparse-pdfimg-'));

describe('PDF images shared between pages', () => {
	it('describes an image used on every page once, and places it on each page', async () => {
		const filePath = path.join(dir, 'shared.pdf');
		fs.writeFileSync(
			filePath,
			f.buildTextPdf(
				[1, 2, 3, 4].map((n) => ({ lines: [`Page ${n} text`], image: true })),
				{ sharedImage: true }
			)
		);
		const describer = vi.fn(async () => 'the course logo');
		const start = Date.now();
		const result = await new DocumentParsingModule({ imageDescriber: describer }).parse({ filePath }, 'markdown');
		// Generous bound: the check is that parsing finishes (0.3.2 never did), not how fast;
		// first-time pdfjs loading is slow when test files run in parallel.
		expect(Date.now() - start).toBeLessThan(20_000);
		expect(describer).toHaveBeenCalledTimes(1);
		for (const n of [1, 2, 3, 4]) {
			expect(result.content).toContain(`> [Image, page ${n}] the course logo`);
		}
	}, 30_000);

	it('still describes page-specific images', async () => {
		const filePath = path.join(dir, 'own.pdf');
		fs.writeFileSync(filePath, f.buildTextPdf([{ lines: ['One'], image: true }, { lines: ['Two'], image: true }]));
		const describer = vi.fn(async (img: { pageNumber?: number }) => `figure on page ${img.pageNumber}`);
		const result = await new DocumentParsingModule({ imageDescriber: describer }).parse({ filePath }, 'markdown');
		expect(describer).toHaveBeenCalledTimes(2);
		expect(result.content).toContain('> [Image, page 2] figure on page 2');
	}, 30_000);
});
