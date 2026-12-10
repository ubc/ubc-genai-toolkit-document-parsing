import { defineConfig } from 'vitest/config';

export default defineConfig({
	test: {
		include: ['test/**/*.test.ts'],
		// Parsing real PDFs loads pdfjs, which takes a few seconds the first time in each test file.
		testTimeout: 30_000,
	},
});
