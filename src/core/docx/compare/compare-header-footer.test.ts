import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, p, texts } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/package/2006/relationships';
type Slot = readonly ['header' | 'footer', 'default' | 'first' | 'even', number, string];

async function packageWithStories(...sections: Slot[][]) {
	const zip = new JSZip();
	const parts = new Map<string, string>();
	const sectionXml = sections.map((slots) => {
		const refs = slots.map(([kind, slot, id, text]) => {
			const target = kind + id;
			const root = kind === 'header' ? 'hdr' : 'ftr';
			zip.file(
				'word/' + target + '.xml',
				'<w:' + root + ' xmlns:w="' + W + '">' + p(text) + '</w:' + root + '>',
			);
			parts.set(
				target,
				'<Relationship Id="' +
					target +
					'" Type="' +
					R +
					'/' +
					kind +
					'" Target="' +
					target +
					'.xml"/>',
			);
			return '<w:' + kind + 'Reference w:type="' + slot + '" r:id="' + target + '"/>';
		});
		return '<w:sectPr>' + refs.join('') + '</w:sectPr>';
	});
	const body = sectionXml
		.map((section, index) =>
			index < sectionXml.length - 1
				? '<w:p><w:pPr>' + section + '</w:pPr><w:r><w:t>Section break</w:t></w:r></w:p>'
				: p('Body') + section,
		)
		.join('');
	zip.file(
		'word/document.xml',
		'<w:document xmlns:w="' +
			W +
			'" xmlns:r="' +
			R +
			'"><w:body>' +
			body +
			'</w:body></w:document>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="' + P + '">' + [...parts.values()].join('') + '</Relationships>',
	);
	return zip.generateAsync({ type: 'uint8array' });
}

it('compares header and footer text by section and slot even when part names differ', async () => {
	const a = await packageWithStories(
		[
			['header', 'default', 1, 'Original header'],
			['header', 'first', 2, 'Original first'],
			['footer', 'even', 1, 'Original footer'],
		],
		[['header', 'default', 3, 'Second original']],
	);
	const b = await packageWithStories(
		[
			['footer', 'even', 8, 'Updated footer'],
			['header', 'first', 9, 'Updated first'],
			['header', 'default', 10, 'Updated header'],
		],
		[['header', 'default', 11, 'Second updated']],
	);
	const result = await compareDocuments(a, b, COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('headersAndFooters');
	expect(listRevisions(result.model)).toHaveLength(8);
	const zip = await JSZip.loadAsync(result.bytes);
	for (const name of ['header10', 'header9', 'footer8', 'header11']) {
		const xml = await zip.file('word/' + name + '.xml')!.async('string');
		expect(xml).toMatch(/<w:ins w:id="\d+"/);
		expect(xml).toMatch(/<w:del w:id="\d+"/);
	}
	for (const [resolve, expected] of [
		[acceptAllRevisions, 'Updated'],
		[rejectAllRevisions, 'Original'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		const [first, second] = reloaded.model.sections ?? [];
		expect(texts(first!.headers!.default!.blocks)).toEqual([expected + ' header']);
		expect(texts(first!.headers!.first!.blocks)).toEqual([expected + ' first']);
		expect(texts(first!.footers!.even!.blocks)).toEqual([expected + ' footer']);
		expect(texts(second!.headers!.default!.blocks)).toEqual(['Second ' + expected.toLowerCase()]);
		expect(listRevisions(reloaded.model)).toEqual([]);
	}
});

it('compares a shared part once and reports conflicting original pairings', async () => {
	const revised = await packageWithStories(
		[['header', 'default', 3, 'New header']],
		[['header', 'default', 3, 'New header']],
	);
	const shared = await packageWithStories(
		[['header', 'default', 1, 'Old header']],
		[['header', 'default', 1, 'Old header']],
	);
	const matched = await compareDocuments(shared, revised, COMPARE_OPTIONS);
	expect(matched.summary).toMatchObject({ insertions: 1, deletions: 1 });
	expect(matched.notCompared).not.toContain('headersAndFooters');
	const split = await packageWithStories(
		[['header', 'default', 1, 'Old header']],
		[['header', 'default', 2, 'Other header']],
	);
	const ambiguous = await compareDocuments(split, revised, COMPARE_OPTIONS);
	expect(ambiguous.notCompared).toContain('headersAndFooters');
	expect(ambiguous.warnings).toEqual([expect.stringContaining('differently shared')]);
	expect(listRevisions(ambiguous.model)).toEqual([]);
});

it('leaves unmatched slots unchanged and reports the omission', async () => {
	const a = await packageWithStories([['header', 'first', 1, 'Old first']]);
	const b = await packageWithStories([['header', 'default', 2, 'New default']]);
	const result = await compareDocuments(a, b, COMPARE_OPTIONS);
	expect(result.notCompared).toContain('headersAndFooters');
	expect(result.warnings).toEqual([expect.stringContaining('added, removed')]);
	expect(texts(result.model.sections![0]!.headers!.default!.blocks)).toEqual(['New default']);
	expect(listRevisions(result.model)).toEqual([]);
});
