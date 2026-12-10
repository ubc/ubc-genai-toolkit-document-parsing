/**
 * Ordinary documents must parse exactly as they did in 0.3.2. The fixture was recorded from 0.3.2 with
 * the same corpus (test/helpers/corpus.cjs), in both output formats, with and without an image describer.
 *
 * The one intended difference: sample.html contains a <style> block, whose CSS text 0.3.2 copied into the
 * output. It is now dropped, and the rest of the output is unchanged.
 */
import fs from 'fs';
import os from 'os';
import path from 'path';
import { describe, it, expect, beforeAll } from 'vitest';
import { DocumentParsingModule } from './helpers/parser';
import baseline from './fixtures/baseline-0.3.2.json';
// eslint-disable-next-line @typescript-eslint/no-var-requires
const { buildCorpus, mockDescriber } = require('./helpers/corpus.cjs');

type Entry = { content: string; detectedInputType: string; slides: unknown[] };
const results = (baseline as { results: Record<string, Entry> }).results;

let docs: Array<{ name: string; filePath: string }>;

beforeAll(async () => {
	docs = await buildCorpus(fs.mkdtempSync(path.join(os.tmpdir(), 'docparse-corpus-')));
});

describe('output for ordinary documents matches 0.3.2', () => {
	it('covers every recorded case', () => {
		expect(Object.keys(results)).toHaveLength(docs.length * 4);
	});

	for (const format of ['markdown', 'text'] as const) {
		for (const withDescriber of [false, true]) {
			it(`${format}, ${withDescriber ? 'with' : 'without'} an image describer`, async () => {
				for (const doc of docs) {
					const slides: unknown[] = [];
					const parser = new DocumentParsingModule({
						imageDescriber: withDescriber ? mockDescriber : undefined,
						onSlide: (s) => {
							slides.push(s);
						},
					});
					const result = await parser.parse({ filePath: doc.filePath }, format);
					const expected = results[`${doc.name}|${format}|${withDescriber ? 'describer' : 'plain'}`];
					expect(result.metadata?.detectedInputType, doc.name).toBe(expected.detectedInputType);
					expect(slides, doc.name).toEqual(expected.slides);
					if (doc.name === 'sample.html') {
						// Same output, minus the CSS text that used to lead it.
						expect(result.content).not.toMatch(/@import|@media/);
						expect(expected.content.endsWith(result.content.trimStart())).toBe(true);
						expect(expected.content.length - result.content.trimStart().length).toBeLessThan(1600);
					} else {
						expect(result.content, doc.name).toBe(expected.content);
					}
				}
			}, 60_000);
		}
	}
});
