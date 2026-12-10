import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS } from '../test-support/compare-docs';
import {
	chartPart,
	chartRun,
	picturePart,
	pictureRun,
	relatedPackage,
	storyPart,
	unresolvedRelationships,
	type RelatedPart,
} from '../test-support/related-package';
import { compareDocuments } from './compare';

const p = (text: string, extra = '') =>
	`<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r>${extra}</w:p>`;
const header = (
	inner: string,
	relationships: RelatedPart['relationships'] = [],
	name = 'word/header1.xml',
	id = 'rIdheader',
) => storyPart(name, 'header', 'hdr', inner, relationships, id);
const headerSection = (...ids: string[]) =>
	`<w:sectPr>${ids.map((id) => `<w:headerReference w:type="default" r:id="${id}"/>`).join('')}</w:sectPr>`;

async function resolve(bytes: Uint8Array, mode: 'accept' | 'reject') {
	const loaded = await loadDocx(bytes);
	const model =
		mode === 'accept' ? acceptAllRevisions(loaded.model) : rejectAllRevisions(loaded.model);
	const saved = await loaded.save(model);
	return { bytes: saved, model: (await loadDocx(saved)).model };
}

/** Drawings of every story of a model: body, headers, footers and notes. */
function drawings(model: DocumentModel) {
	const stories = [
		model.blocks,
		...(model.sections ?? []).flatMap((section) =>
			[section.headers?.default, section.footers?.default].flatMap((story) =>
				story ? [story.blocks] : [],
			),
		),
		...(model.footnotes ?? []).map((note) => note.blocks),
	];
	return stories.flatMap((blocks) =>
		blocks.flatMap((block) =>
			block.type === 'paragraph' ? block.runs.flatMap((run) => (run.image ? [run.image] : [])) : [],
		),
	);
}

async function check(original: Uint8Array, revised: Uint8Array) {
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	expect(result.warnings).toEqual([]);
	expect(result.notCompared).toEqual([]);
	expect(listRevisions(result.model).length).toBeGreaterThan(0);
	expect(await unresolvedRelationships(result.bytes)).toEqual([]);
	const accepted = await resolve(result.bytes, 'accept');
	const rejected = await resolve(result.bytes, 'reject');
	expect(await unresolvedRelationships(rejected.bytes)).toEqual([]);
	return { result, accepted, rejected };
}

describe('compareDocuments carries parts the original content relates to', () => {
	it('keeps a deleted chart with its embedded workbook', async () => {
		const parts = chartPart();
		parts[0]!.from = { id: 'rIdChart', type: 'chart' };
		const original = await relatedPackage(
			p('Before ') + `<w:p>${chartRun('rIdChart')}</w:p>` + p('After'),
			parts,
		);
		const revised = await relatedPackage(p('Before ') + p('After'));
		const { result, accepted, rejected } = await check(original, revised);
		const zip = await JSZip.loadAsync(result.bytes);
		const charts = Object.keys(zip.files).filter((name) => /^word\/charts\/[^/]+\.xml$/.test(name));
		expect(charts).toHaveLength(1);
		expect(Object.keys(zip.files).some((name) => name.startsWith('word/embeddings/'))).toBe(true);
		expect(drawings(accepted.model)).toHaveLength(0);
		expect(drawings(rejected.model)).toHaveLength(1);
	});

	it('keeps a picture deleted from a header', async () => {
		const original = await relatedPackage(
			p('Body'),
			[
				header(p('Header ', pictureRun('rIdPic')), [['rIdPic', 'image', 'media/image1.png']]),
				picturePart(),
			],
			headerSection('rIdheader'),
		);
		const revised = await relatedPackage(
			p('Body'),
			[header(p('Header '))],
			headerSection('rIdheader'),
		);
		const { accepted, rejected } = await check(original, revised);
		expect(drawings(accepted.model)).toHaveLength(0);
		expect(drawings(rejected.model)).toHaveLength(1);
	});

	it('keeps a picture deleted from a footnote', async () => {
		const notes = (inner: string, relationships: RelatedPart['relationships'] = []) =>
			storyPart(
				'word/footnotes.xml',
				'footnotes',
				'footnotes',
				`<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
					`<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
					`<w:footnote w:id="1">${inner}</w:footnote>`,
				relationships,
			);
		const body = p('Text', '<w:r><w:footnoteReference w:id="1"/></w:r>');
		const original = await relatedPackage(body, [
			notes(p('Note ', pictureRun('rIdPic')), [['rIdPic', 'image', 'media/image1.png']]),
			picturePart(),
		]);
		const revised = await relatedPackage(body, [notes(p('Note '))]);
		const { accepted, rejected } = await check(original, revised);
		expect(drawings(accepted.model)).toHaveLength(0);
		expect(drawings(rejected.model)).toHaveLength(1);
	});

	it('keeps the links and pictures of a comment on deleted text', async () => {
		const comment = storyPart(
			'word/comments.xml',
			'comments',
			'comments',
			`<w:comment w:id="0" w:author="Reviewer" w:initials="R">${p(
				'Note ',
				`<w:hyperlink r:id="rIdLink"><w:r><w:t>site</w:t></w:r></w:hyperlink>${pictureRun('rIdPic')}`,
			)}</w:comment>`,
			[
				['rIdLink', 'hyperlink', 'https://example.com/comment', true],
				['rIdPic', 'image', 'media/image1.png'],
			],
		);
		const original = await relatedPackage(
			p('Keep. ') +
				`<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Gone.</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`,
			[comment, picturePart()],
		);
		const revised = await relatedPackage(p('Keep. '));
		const { result, rejected } = await check(original, revised);
		const zip = await JSZip.loadAsync(result.bytes);
		const xml = await zip.file('word/comments.xml')!.async('string');
		expect(xml).toMatch(/<w:hyperlink [^>]*r:id="[^"]+"/);
		expect(xml).toMatch(/r:embed="[^"]+"/);
		const rels = await zip.file('word/_rels/comments.xml.rels')!.async('string');
		expect(rels).toContain('https://example.com/comment');
		expect(rejected.model.comments?.map((item) => item.text)).toEqual(['Note site']);
	});

	it('restores a section header with a picture when the revised links it to the previous one', async () => {
		const sections = (second: string) =>
			`<w:p><w:pPr>${headerSection('rIdh1')}</w:pPr><w:r><w:t>One</w:t></w:r></w:p>${p('Two')}` +
			second;
		const original = await relatedPackage(
			sections(headerSection('rIdh2')),
			[
				header(p('First header'), [], 'word/header1.xml', 'rIdh1'),
				header(
					p('Own header ', pictureRun('rIdPic')),
					[['rIdPic', 'image', 'media/image1.png']],
					'word/header2.xml',
					'rIdh2',
				),
				picturePart(),
			],
			'',
		);
		const revised = await relatedPackage(
			sections('<w:sectPr/>'),
			[header(p('First header'), [], 'word/header1.xml', 'rIdh1')],
			'',
		);
		const { accepted, rejected } = await check(original, revised);
		const text = (model: DocumentModel) =>
			model.sections?.map((section) =>
				section.headers?.default?.blocks.flatMap((block) =>
					block.type === 'paragraph' ? [block.runs.map((run) => run.text).join('')] : [],
				),
			);
		expect(text(rejected.model)?.[1]).toEqual(['Own header ']);
		expect(drawings(rejected.model)).toHaveLength(1);
		expect(text(accepted.model)?.[1] ?? text(accepted.model)?.[0]).toEqual(['First header']);
		expect(drawings(accepted.model)).toHaveLength(0);
	});
});
