/**
 * The PPTX XML readers must give the same results as the regular expressions they replaced, and take
 * linear time on malformed XML.
 */
import fs from 'fs';
import os from 'os';
import path from 'path';
import { describe, it, expect } from 'vitest';
import { DocumentParsingModule } from './helpers/parser';
import { readParagraphRuns, readRelationships, readSlideIds, readEmbedIds, readAttribute } from '../src/ooxml';
// eslint-disable-next-line @typescript-eslint/no-var-requires
const f = require('./helpers/fixtures.cjs');

// --- The previous regex-based implementations, kept here as the reference. ---
function oldParagraphRuns(xml: string): string[][] {
	const out: string[][] = [];
	const paragraphRegex = /<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g;
	let p: RegExpExecArray | null;
	while ((p = paragraphRegex.exec(xml)) !== null) {
		const runs: string[] = [];
		const runRegex = /<a:t>([\s\S]*?)<\/a:t>/g;
		let r: RegExpExecArray | null;
		while ((r = runRegex.exec(p[1])) !== null) runs.push(r[1]);
		out.push(runs);
	}
	return out;
}
function oldAttr(tag: string, name: string) {
	const m = tag.match(new RegExp(`\\b${name}="([^"]*)"`));
	return m ? m[1] : undefined;
}
function oldRelationships(xml: string) {
	const rels: Array<{ id: string; type: string; target: string }> = [];
	const re = /<Relationship\b[^>]*\/?>/g;
	let m: RegExpExecArray | null;
	while ((m = re.exec(xml)) !== null) {
		const id = oldAttr(m[0], 'Id');
		const type = oldAttr(m[0], 'Type');
		const target = oldAttr(m[0], 'Target');
		if (id && type && target) rels.push({ id, type, target });
	}
	return rels;
}
function oldSlideIds(xml: string) {
	const ids: string[] = [];
	const re = /<p:sldId\b[^>]*\br:id="([^"]+)"/g;
	let m: RegExpExecArray | null;
	while ((m = re.exec(xml)) !== null) ids.push(m[1]);
	return ids;
}
function oldEmbeds(xml: string) {
	const ids: string[] = [];
	const re = /r:embed="([^"]+)"/g;
	let m: RegExpExecArray | null;
	while ((m = re.exec(xml)) !== null) ids.push(m[1]);
	return ids;
}

// Deterministic pseudo-random generator for the comparison corpus.
function rng(seed: number) {
	return () => {
		seed = (seed * 1103515245 + 12345) & 0x7fffffff;
		return seed / 0x7fffffff;
	};
}
const PIECES = [
	'<a:p>', '<a:p lvl="1">', '</a:p>', '<a:pPr/>', '<a:t>', '</a:t>', 'Hello', ' world', '&amp;', '<a:r>', '</a:r>',
	'<Relationship Id="rId1" Type="t/slide" Target="slides/s1.xml"/>', '<Relationships>', '<Relationship ', 'Id="x"',
	'<p:sldId id="256" r:id="rId2"/>', '<p:sldIdLst>', 'r:embed="rIdImg1"', 'r:embed=""', '>', '"', ' ', '\n',
];
function randomXml(rand: () => number, length: number) {
	let s = '';
	while (s.length < length) s += PIECES[Math.floor(rand() * PIECES.length)];
	return s;
}

describe('PPTX XML readers', () => {
	it('match the previous regular expressions on well-formed and malformed XML', () => {
		const rand = rng(42);
		for (let i = 0; i < 2000; i++) {
			const xml = randomXml(rand, 20 + Math.floor(rand() * 400));
			expect(readParagraphRuns(xml)).toEqual(oldParagraphRuns(xml));
			expect(readRelationships(xml)).toEqual(oldRelationships(xml));
			expect(readSlideIds(xml)).toEqual(oldSlideIds(xml));
			expect(readEmbedIds(xml)).toEqual(oldEmbeds(xml));
		}
	});

	it('reads attributes like the previous implementation', () => {
		const tag = '<Relationship xId="no" Id="rId7" Type="t" Target="../media/a.png" TargetMode="External"/>';
		for (const name of ['Id', 'Type', 'Target', 'TargetMode', 'Missing']) {
			expect(readAttribute(tag, name)).toEqual(oldAttr(tag, name));
		}
	});

	it('takes linear time on unclosed tags', () => {
		const cases = [
			'<a:p>'.repeat(200_000),
			'<a:p><a:t>'.repeat(100_000) + '</a:p>',
			'<Relationship '.repeat(100_000),
			'<p:sldId r:id="'.repeat(100_000),
			'r:embed="'.repeat(200_000),
		];
		for (const xml of cases) {
			const start = Date.now();
			readParagraphRuns(xml);
			readRelationships(xml);
			readSlideIds(xml);
			readEmbedIds(xml);
			expect(Date.now() - start).toBeLessThan(1000);
		}
	});
});

describe('PPTX parsing of malformed decks', () => {
	const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'docparse-pptx-'));

	it('parses a slide full of unclosed paragraph tags quickly', async () => {
		const filePath = path.join(dir, 'unclosed.pptx');
		fs.writeFileSync(filePath, await f.buildPptx([{ rawXml: '<p:sld>' + '<a:p>'.repeat(160_000) + '</p:sld>' }]));
		const start = Date.now();
		const result = await new DocumentParsingModule().parse({ filePath }, 'markdown');
		expect(Date.now() - start).toBeLessThan(2000);
		expect(result.content).toBe('## Slide 1');
	});

	it('parses presentation relationships full of unclosed tags quickly', async () => {
		const filePath = path.join(dir, 'rels.pptx');
		fs.writeFileSync(
			filePath,
			await f.buildPptx([{ paragraphs: ['Only slide'] }], {
				rawPresentationRels: '<Relationships>' + '<Relationship '.repeat(50_000),
			})
		);
		const start = Date.now();
		const result = await new DocumentParsingModule().parse({ filePath }, 'markdown');
		expect(Date.now() - start).toBeLessThan(2000);
		expect(result.content).toContain('Only slide');
	});
});
