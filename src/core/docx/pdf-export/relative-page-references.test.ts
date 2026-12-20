import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, sectionsOf } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { openPdf } from '../../pdf/index';
import { pageReference, relativePageReferenceText } from '../page-reference-field';
import { exportDocxPdf, type DocxPdfOptions } from './export-pdf';

// PAGEREF \p shows "above" or "below" when it is on its bookmark's page, else "on page N".

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFakeMeasurer();

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const field = (instruction: string, cached: string) =>
	`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
	`<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(cached)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const pageBreak = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const marked = (id: number, name: string, text: string) =>
	`<w:p><w:bookmarkStart w:id="${id}" w:name="${name}"/>${run(text)}<w:bookmarkEnd w:id="${id}"/></w:p>`;

async function pagesText(body: string, options: DocxPdfOptions = {}): Promise<string[]> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes } = await exportDocxPdf(model, { measurer, ...options });
	const pdf = await openPdf(bytes);
	const texts: string[] = [];
	for (let index = 0; index < pdf.pageCount; index++)
		texts.push(
			(await pdf.page(index)).spans
				.map((span) => span.text.trim())
				.filter(Boolean)
				.join(' '),
		);
	return texts;
}

// Word 16.0.20625 uses one in the section's number format for header/footer bookmarks,
// even when the first PAGE is B or iv. From the body a linked story uses its last section.
it.each([true, false])(
	'resolves header and footer targets across sections (linked=%s)',
	async (linked) => {
		const zip = new JSZip();
		const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const slots = (id: string) =>
			`<w:headerReference w:type="default" r:id="h${id}"/><w:footerReference w:type="default" r:id="f${id}"/>`;
		const refs = (name: string) =>
			field(`PAGEREF ${name}`, '9') + run(' ') + field(`PAGEREF ${name} \\p`, 'cached');
		const marker = (id: number, name: string) =>
			`<w:bookmarkStart w:id="${id}" w:name="${name}"/>${run(name)}<w:bookmarkEnd w:id="${id}"/>`;
		const body = run('Body ') + refs('Head') + run(' to ') + refs('Foot');
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}" xmlns:r="${r}"><w:body>` +
				`<w:p><w:pPr><w:sectPr>${slots('1')}<w:pgNumType w:fmt="upperLetter" w:start="2"/></w:sectPr></w:pPr>${body}</w:p>` +
				`<w:p>${body}</w:p><w:sectPr>${linked ? '' : slots('2')}<w:pgNumType w:fmt="lowerRoman" w:start="4"/></w:sectPr></w:body></w:document>`,
		);
		const rels: string[] = [];
		for (const [kind, tag, runs] of [
			['header', 'hdr', marker(10, 'Head') + run(' ') + refs('head') + run(' to ') + refs('Foot')],
			[
				'footer',
				'ftr',
				run('Footer ') + refs('HEAD') + run(' to ') + refs('foot') + run(' ') + marker(11, 'Foot'),
			],
		] as const) {
			for (const id of ['1', '2']) {
				rels.push(
					`<Relationship Id="${kind[0]}${id}" Type="${r}/${kind}" Target="${kind}${id}.xml"/>`,
				);
				zip.file(
					`word/${kind}${id}.xml`,
					`<w:${tag} xmlns:w="${W}"><w:p>${id === '1' ? runs : run('Other')}</w:p></w:${tag}>`,
				);
			}
		}
		zip.file(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const pdf = await openPdf((await exportDocxPdf(model, { measurer })).bytes);
		expect(pdf.pageCount).toBe(2);
		for (const index of [0, 1]) {
			const text = (await pdf.page(index)).spans
				.map((s) => s.text)
				.join(' ')
				.replace(/\s+/g, ' ');
			const target = linked ? 'i' : 'A';
			expect(text).toContain(`Body ${target} on page ${target} to ${target} on page ${target}`);
			if (index === 1 && !linked) expect(text).toContain('Other');
			else {
				const one = index === 0 ? 'A' : 'i';
				expect(text).toContain(`Head ${one} above to ${one} below`);
				expect(text).toContain(`Footer ${one} above to ${one} below Foot`);
			}
		}
	},
);

// In Word 16.0.20625 each of the six stories referenced all six bookmarks. Even the
// first-page header sees the default footer as "above", despite their printed order.
it('uses Word story order for relative page references between headers and footers', async () => {
	const model = createDocument();
	model.blocks = [1, 2, 3].map((n) => ({
		type: 'paragraph',
		id: `p${n}`,
		pageBreakBefore: n > 1,
		runs: [{ text: `Page ${n}` }],
	}));
	model.evenAndOddHeaders = true;
	const names = ['HE', 'HD', 'HF', 'FE', 'FD', 'FF'];
	const story = (id: string) => ({
		blocks: [
			{
				type: 'paragraph' as const,
				id,
				bookmarks: [id],
				runs: [
					{ text: id },
					...names.flatMap((name) => [
						{ text: ' ' },
						{ text: 'old', field: { instr: `PAGEREF ${name} \\p`, simple: true } },
					]),
				],
			},
		],
	});
	model.sections = sectionsOf(model).map((section) => ({
		...section,
		titlePage: true,
		pageNumbering: { start: 4, format: 'lowerRoman' },
		headers: { even: story('HE'), default: story('HD'), first: story('HF') },
		footers: { even: story('FE'), default: story('FD'), first: story('FF') },
	}));
	const pdf = await openPdf((await exportDocxPdf(model, { measurer })).bytes);
	const expected = [
		['HF above above above above above below', 'FF above above above above above above'],
		['HD above above below below below below', 'FD above above below above above below'],
		['HE above below below below below below', 'FE above above below above below below'],
	];
	expect(pdf.pageCount).toBe(expected.length);
	for (const [index, stories] of expected.entries()) {
		const text = (await pdf.page(index)).spans
			.map((s) => s.text)
			.join(' ')
			.replace(/\s+/g, ' ');
		for (const line of stories) expect(text).toContain(line);
	}
});

// Word 16.0.20625, three pages numbered iv to vi with a bookmark on each, all three
// referenced by the repeating header and footer. Even on page v Word wrote "on page v".
it.each([
	['PAGEREF target', 'en', 'v'],
	['PAGEREF target \\p \\h', 'en', 'on page v'],
	['PAGEREF target \\p', 'nl-NL', 'op pagina v'],
])('exports %s from repeating headers and footers (%s)', async (instr, language, label) => {
	const model = createDocument();
	model.blocks = [
		{ type: 'paragraph', id: 'first', runs: [{ text: 'First page' }] },
		{
			type: 'paragraph',
			id: 'second',
			pageBreakBefore: true,
			bookmarks: ['Target'],
			runs: [{ text: 'Second page' }],
		},
	];
	const story = (id: string) => ({
		blocks: [
			{
				type: 'paragraph' as const,
				id,
				runs: [
					{ text: id + ' ' },
					{ text: 'old', field: { instr, simple: true } },
					{ text: ' ' },
					{ text: 'locked', field: { instr, simple: true }, fieldFlags: { locked: true } },
					{ text: ' missing', field: { instr: 'PAGEREF Unknown \\p', simple: true } },
				],
			},
		],
	});
	model.sections = sectionsOf(model).map((section) => ({
		...section,
		pageNumbering: { start: 4, format: 'lowerRoman' },
		headers: { default: story('Header') },
		footers: { default: story('Footer') },
	}));
	const pdf = await openPdf(
		(await exportDocxPdf(model, { measurer, pageReferenceLanguage: language })).bytes,
	);
	expect(pdf.pageCount).toBe(2);
	for (let index = 0; index < pdf.pageCount; index++) {
		const text = (await pdf.page(index)).spans.map((span) => span.text).join('');
		expect(text).toContain('Header ' + label + ' locked missing');
		expect(text).toContain('Footer ' + label + ' locked missing');
	}
	expect(model.sections[0]?.headers?.default?.blocks).toEqual(story('Header').blocks);
});

describe('PAGEREF \\p', () => {
	it('reads the switch beside \\h and MERGEFORMAT', () => {
		expect(pageReference('PAGEREF _Ref1 \\p \\h \\* MERGEFORMAT')).toEqual({
			bookmark: '_ref1',
			relative: true,
		});
		expect(pageReference('PAGEREF _Ref1 \\h')).toEqual({ bookmark: '_ref1', relative: false });
		expect(pageReference('PAGEREF _Ref1 \\* roman')).toBeUndefined();
	});

	it('says above or below on the same page, and the page otherwise', async () => {
		const [first, second] = await pagesText(
			marked(1, 'Before', 'Before text') +
				`<w:p>${run('Up ')}${field('PAGEREF Before \\p \\h', 'x')}${run(' Down ')}${field('PAGEREF After \\p', 'x')}${run(' Far ')}${field('PAGEREF Later \\p', 'x')}</w:p>` +
				marked(2, 'After', 'After text') +
				pageBreak +
				marked(3, 'Later', 'Later text') +
				`<w:p>${run('Back ')}${field('PAGEREF Before \\p', 'x')}</w:p>`,
		);
		expect(first).toContain('Up above Down below Far on page 2');
		expect(second).toContain('Back on page 1');
	});

	const relativeBody = (language?: string) => {
		const lang = language ? `<w:rPr><w:lang w:val="${language}"/></w:rPr>` : '';
		const reference = (name: string) =>
			field(`PAGEREF ${name} \\p`, 'x').replaceAll('<w:r>', `<w:r>${lang}`);
		return (
			marked(1, 'Before', 'Before text') +
			`<w:p>${run('Up ')}${reference('Before')}${run(' Down ')}${reference('After')}${run(' Far ')}${reference('Later')}</w:p>` +
			marked(2, 'After', 'After text') +
			pageBreak +
			marked(3, 'Later', 'Later text')
		);
	};

	it("keeps Word's own language whatever the field language is", async () => {
		// An English Word 16 showed the English words for fields in German, Japanese and 22 other
		// languages.
		for (const language of ['de-DE', 'ja-JP', 'nl-NL'])
			expect((await pagesText(relativeBody(language)))[0]).toContain(
				'Up above Down below Far on page 2',
			);
	});

	it('says the words in the display language the host names', async () => {
		const text = async (language: string) =>
			(await pagesText(relativeBody('en-US'), { pageReferenceLanguage: language }))[0];
		expect(await text('nl-NL')).toContain('Up boven Down onder Far op pagina 2');
		expect(await text('es')).toContain('Up por encima Down por debajo Far en la página 2');
		expect(await text('it-IT')).toContain('Up sopra Down sotto Far nella pagina 2');
		// Without words a Microsoft source agrees on, German keeps the English ones.
		expect(await text('de-DE')).toContain('Up above Down below Far on page 2');
	});

	it('compares positions within one paragraph', () => {
		const at = { page: 0, order: 3, label: '1' };
		expect(relativePageReferenceText({ ...at, offset: 10 }, { ...at, offset: 2 })).toBe('above');
		expect(relativePageReferenceText({ ...at, offset: 2 }, { ...at, offset: 10 })).toBe('below');
	});

	it('finds a bookmark on the later page of a paragraph that spans pages', async () => {
		const words = Array.from({ length: 1200 }, (_, i) => `word${i}`).join(' ');
		const texts = await pagesText(
			`<w:p>${run('Ref ')}${field('PAGEREF Late \\h', 'x')}${run(' Rel ')}${field('PAGEREF Late \\p', 'x')}</w:p>` +
				`<w:p>${run(words)}<w:bookmarkStart w:id="1" w:name="Late"/>${run(' marked')}<w:bookmarkEnd w:id="1"/></w:p>`,
		);
		expect(texts.length).toBeGreaterThan(1);
		const page = texts.findIndex((text) => text.includes('marked')) + 1;
		expect(page).toBeGreaterThan(1);
		expect(texts[0]).toContain(`Ref ${page} Rel on page ${page}`);
	});
});
