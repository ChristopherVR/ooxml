import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, bodyText } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** One section: its paragraphs, its own default header (if any) and its page width. */
interface Section {
	paragraphs: string[];
	header?: string;
	width: number;
}

async function sectioned(sections: Section[]): Promise<Uint8Array> {
	const zip = new JSZip();
	const rels: string[] = [];
	const types: string[] = [];
	const body = sections
		.map((section, index) => {
			let refs = '';
			if (section.header) {
				const id = `header${index + 1}`;
				zip.file(
					`word/${id}.xml`,
					`<w:hdr xmlns:w="${W}"><w:p><w:r><w:t>${section.header}</w:t></w:r></w:p></w:hdr>`,
				);
				types.push(
					`<Override PartName="/word/${id}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`,
				);
				rels.push(`<Relationship Id="${id}" Type="${R}/header" Target="${id}.xml"/>`);
				refs = `<w:headerReference w:type="default" r:id="${id}"/>`;
			}
			const sectPr = `<w:sectPr>${refs}<w:pgSz w:w="${section.width}" w:h="15840"/></w:sectPr>`;
			const last = index === sections.length - 1;
			return section.paragraphs
				.map((text, at) =>
					!last && at === section.paragraphs.length - 1
						? `<w:p><w:pPr>${sectPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
						: `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`,
				)
				.join('')
				.concat(last ? sectPr : '');
		})
		.join('');
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
			types.join('') +
			'</Types>',
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${P}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${P}">${rels.join('')}</Relationships>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/** Each section as [the text of the paragraph it ends at, its own header text, page width]. */
function sections(model: DocumentModel) {
	const text = new Map(
		model.blocks.flatMap((block) =>
			block.type === 'paragraph' ? [[block.id, block.runs.map((run) => run.text).join('')]] : [],
		),
	);
	return (model.sections ?? []).map((section, index, all) => [
		index === all.length - 1 ? 'final' : text.get(section.endsAtBlockId),
		section.headers?.default?.blocks.flatMap((block) =>
			block.type === 'paragraph' ? [block.runs.map((run) => run.text).join('')] : [],
		)[0],
		section.pageWidthTwips,
	]);
}

async function resolve(bytes: Uint8Array, mode: 'accept' | 'reject') {
	const loaded = await loadDocx(bytes);
	const model =
		mode === 'accept' ? acceptAllRevisions(loaded.model) : rejectAllRevisions(loaded.model);
	return (await loadDocx(await loaded.save(model))).model;
}

const TWO: Section[] = [
	{
		paragraphs: ['Alpha one text here.', 'Alpha two text here.'],
		header: 'Header A',
		width: 12240,
	},
	{ paragraphs: ['Omega closing text.'], header: 'Header Z', width: 12240 },
];
const THREE_SPLIT: Section[] = [
	{ paragraphs: ['Alpha one text here.'], header: 'Header A', width: 12240 },
	{ paragraphs: ['Alpha two text here.'], header: 'Header N', width: 15840 },
	{ paragraphs: ['Omega closing text.'], header: 'Header Z', width: 12240 },
];
const THREE_NEW: Section[] = [
	{
		paragraphs: ['Alpha one text here.', 'Alpha two text here.'],
		header: 'Header A',
		width: 12240,
	},
	{ paragraphs: ['A whole new section paragraph.'], header: 'Header N', width: 15840 },
	{ paragraphs: ['Omega closing text.'], header: 'Header Z', width: 12240 },
];

describe('compareDocuments with different section counts', () => {
	for (const [name, original, revised] of [
		['a break added inside existing text', TWO, THREE_SPLIT],
		['a break removed from existing text', THREE_SPLIT, TWO],
		['a section added with new text', TWO, THREE_NEW],
		['a section removed with its text', THREE_NEW, TWO],
	] as const)
		it(`pairs sections by their breaks: ${name}`, async () => {
			const [before, after] = await Promise.all([sectioned(original), sectioned(revised)]);
			const result = await compareDocuments(before, after, COMPARE_OPTIONS);
			expect(result.notCompared).not.toContain('sections');
			expect(result.notCompared).not.toContain('headersAndFooters');
			expect(listRevisions(result.model).length).toBeGreaterThan(0);
			const expected = async (bytes: Uint8Array) => {
				const { model } = await loadDocx(bytes);
				return { body: bodyText(model), sections: sections(model) };
			};
			for (const [mode, bytes] of [
				['accept', after],
				['reject', before],
			] as const) {
				const model = await resolve(result.bytes, mode);
				expect({ body: bodyText(model), sections: sections(model) }).toEqual(await expected(bytes));
			}
		});
});
