// A corpus of ordinary documents used to check that normal output does not change.
// Builds the synthetic files into `dir` and returns [{ name, filePath }].
const fs = require('fs');
const path = require('path');
const { createHash } = require('crypto');
const f = require('./fixtures.cjs');

const SAMPLES = path.join(__dirname, '..', '..', 'example', 'src', 'data');

async function buildCorpus(dir) {
	fs.mkdirSync(dir, { recursive: true });
	const out = [];
	for (const name of ['sample.md', 'sample.html', 'sample.pdf', 'sample.docx']) {
		out.push({ name, filePath: path.join(SAMPLES, name) });
	}

	const write = (name, buf) => {
		const filePath = path.join(dir, name);
		fs.writeFileSync(filePath, buf);
		out.push({ name, filePath });
	};

	// DOCX with headings, plain text with markup-like characters, and two images.
	write(
		'rich.docx',
		await f.buildDocx(
			[
				f.docxParagraph('Course outline', 'Heading1'),
				f.docxParagraph('Week 1 covers limits & continuity; see the notes below.'),
				f.docxImage('rIdImg1', 'Diagram'),
				f.docxParagraph('Inequalities such as a < b and b > c appear often.'),
				f.docxImage('rIdImg2', 'Photo'),
				f.docxParagraph('Final paragraph with   several   spaces.'),
			].join(''),
			{
				rels:
					'<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' +
					'<Relationship Id="rIdImg2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.png"/>',
				files: { 'word/media/image1.png': f.uniquePng(1), 'word/media/image2.png': f.uniquePng(2) },
			}
		)
	);

	// PPTX: slides in non-file order, multi-run paragraphs, XML entities, notes, images,
	// and a logo repeated on every slide (decorative).
	const logo = { name: 'logo.png', data: f.uniquePng(99) };
	write(
		'deck.pptx',
		await f.buildPptx(
			[
				{
					paragraphs: ['Introduction', ['Welcome to ', 'MATH 100', ' & friends'], 'Bring a calculator'],
					notes: ['Remind students about office hours.'],
					images: [logo, { name: 'chart1.png', data: f.uniquePng(11) }],
				},
				{ paragraphs: ['Limits', 'x → 0 means x approaches 0', 'Use < and > carefully'], images: [logo] },
				{
					paragraphs: ['Derivatives', ['f′(x) = ', 'lim h→0']],
					notes: ['Draw the tangent line.', 'Ask for questions.'],
					images: [logo, { name: 'photo.jpeg', data: f.JPEG_1x1 }],
				},
				{ paragraphs: ['Summary'], images: [logo] },
				{ paragraphs: ['Practice problems', '1. Find the limit', '2. Differentiate'], images: [logo] },
				{ paragraphs: ['Questions?'], images: [logo] },
			],
			{ order: [1, 0, 2, 3, 4, 5] }
		)
	);

	// Text PDF where each image-bearing page has its own (distinct) image.
	write(
		'pages.pdf',
		f.buildTextPdf(
			[
				{ lines: ['Lecture 3: Vectors', 'A vector has magnitude and direction.'], image: true },
				{ lines: ['Dot product', 'a . b = |a||b| cos theta'] },
				{ lines: ['Cross product', 'Defined in three dimensions.'], image: true },
			],
			{ sharedImage: false }
		)
	);

	// HTML with ordinary structure and links.
	write(
		'page.html',
		Buffer.from(
			'<!doctype html><html><head><title>Syllabus</title></head><body><h1>Syllabus</h1><p>Read <a href="https://example.com/notes">the notes</a> and <a href="#week2">week 2</a>.</p><ul><li>Item one</li><li>Item <em>two</em></li></ul><table><tr><td>A</td><td>B</td></tr></table><pre><code>x = 1\ny = 2</code></pre></body></html>'
		)
	);
	return out;
}

/** Deterministic stand-in for a vision model. */
async function mockDescriber(image) {
	const h = createHash('sha1').update(image.data).digest('hex').slice(0, 8);
	return `${image.source} image ${h} (${image.mimeType}) at ${image.slideNumber ?? image.pageNumber ?? image.imageIndex}`;
}

module.exports = { buildCorpus, mockDescriber };
