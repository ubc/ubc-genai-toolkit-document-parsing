/**
 * Plain-text output: long runs of whitespace or `#` must convert quickly, and ordinary text is unchanged.
 */
import fs from 'fs';
import os from 'os';
import path from 'path';
import markdownToText from 'markdown-to-text';
import { describe, it, expect } from 'vitest';
import { compactMarkdownForText, markdownToPlainText } from '../src/text-safety';
import { DocumentParsingModule } from './helpers/parser';
// eslint-disable-next-line @typescript-eslint/no-var-requires
const f = require('./helpers/fixtures.cjs');

const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'docparse-text-'));

function rng(seed: number) {
	return () => {
		seed = (seed * 1103515245 + 12345) & 0x7fffffff;
		return seed / 0x7fffffff;
	};
}

describe('compactMarkdownForText', () => {
	it('leaves text without long runs exactly as it is', () => {
		const samples = [
			'# Heading\n\nSome *text*  with two spaces.\n\n- a\n- b\n\n    code',
			'Tabs\tand spaces\n\n\nthree newlines',
			'###### Six hashes\n####### seven',
		];
		for (const s of samples) {
			expect(compactMarkdownForText(s)).toBe(s);
			expect(markdownToPlainText(s)).toBe(markdownToText(s));
		}
	});

	it('shortens long whitespace runs according to the line breaks they contain', () => {
		expect(compactMarkdownForText('a' + ' '.repeat(20) + 'b')).toBe('a b');
		expect(compactMarkdownForText('a' + ' \n'.repeat(1) + ' '.repeat(20) + 'b')).toBe('a\nb');
		expect(compactMarkdownForText('a' + ' \n'.repeat(5) + 'b')).toBe('a\n\nb');
		expect(compactMarkdownForText('#'.repeat(40) + ' x')).toBe('###### x');
	});

	it('converts whitespace-heavy and #-heavy text quickly', () => {
		const cases = [
			'a' + ' '.repeat(20_000) + 'x',
			'a' + ' '.repeat(20_000) + 'x',
			'#'.repeat(20_000),
			(' '.repeat(7) + 'x').repeat(5_000),
			(' '.repeat(7) + '#'.repeat(15) + ' '.repeat(7) + '\n').repeat(2_000),
		];
		for (const s of cases) {
			const start = Date.now();
			markdownToPlainText(s);
			// Generous bound to allow for a busy machine; the unbounded case took over 25s.
			expect(Date.now() - start, JSON.stringify(s.slice(0, 20))).toBeLessThan(3000);
		}
	});

	it('converts random mixes of whitespace, # and text quickly', () => {
		const rand = rng(7);
		const alphabet = [' ', ' ', ' ', '\n', '\t', ' ', '#', 'a', '*', '-', '\r'];
		for (let i = 0; i < 50; i++) {
			let s = '';
			for (let k = 0; k < 4000; k++) s += alphabet[Math.floor(rand() * alphabet.length)];
			const start = Date.now();
			markdownToPlainText(s);
			expect(Date.now() - start).toBeLessThan(1000);
		}
	});
});

describe('plain-text output of uploaded files with long whitespace runs', () => {
	const spaces = 'a' + ' '.repeat(400) + 'x';

	it('Markdown file', async () => {
		const filePath = path.join(dir, 'spaces.md');
		fs.writeFileSync(filePath, spaces);
		const start = Date.now();
		const r = await new DocumentParsingModule().parse({ filePath }, 'text');
		expect(Date.now() - start).toBeLessThan(2000);
		expect(r.content.trim()).toBe('a x');
	});

	it('HTML file with preformatted text', async () => {
		const filePath = path.join(dir, 'spaces.html');
		fs.writeFileSync(filePath, `<html><body><pre>${spaces}</pre></body></html>`);
		const start = Date.now();
		await new DocumentParsingModule().parse({ filePath }, 'text');
		expect(Date.now() - start).toBeLessThan(2000);
	});

	it('PPTX file, including the per-slide callback in Markdown mode', async () => {
		const filePath = path.join(dir, 'spaces.pptx');
		fs.writeFileSync(filePath, await f.buildPptx([{ paragraphs: [spaces] }]));
		const slides: string[] = [];
		const start = Date.now();
		await new DocumentParsingModule({ onSlide: (s) => void slides.push(s.text) }).parse({ filePath }, 'markdown');
		await new DocumentParsingModule().parse({ filePath }, 'text');
		expect(Date.now() - start).toBeLessThan(2000);
		expect(slides[0]).toContain('a x');
	});
});
