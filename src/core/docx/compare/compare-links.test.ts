import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS } from '../test-support/compare-docs';
import { relatedPackage } from '../test-support/related-package';
import { compareDocuments } from './compare';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const link = (text: string) => `<w:hyperlink r:id="rIdL">${run(text)}</w:hyperlink>`;
const linked = (body: string, href = 'https://a.example/') =>
	relatedPackage(`<w:p>${body}</w:p>`, [], '<w:sectPr/>', [['rIdL', 'hyperlink', href, true]]);

/** The paragraph's text with each link's target (from a link or a HYPERLINK field) after it. */
function linkedText(model: DocumentModel): string {
	const block = model.blocks[0];
	if (block?.type !== 'paragraph') return '';
	return block.runs
		.map((run) => {
			const target = run.link?.href ?? /HYPERLINK "([^"]+)"/.exec(run.field?.instr ?? '')?.[1];
			return target ? `[${run.text}](${target})` : run.text;
		})
		.join('');
}

async function resolve(bytes: Uint8Array, mode: 'accept' | 'reject') {
	const loaded = await loadDocx(bytes);
	const model =
		mode === 'accept' ? acceptAllRevisions(loaded.model) : rejectAllRevisions(loaded.model);
	return (await loadDocx(await loaded.save(model))).model;
}

describe('compareDocuments hyperlinks', () => {
	it.each([
		[
			'a changed target',
			link('site'),
			'https://a.example/',
			link('site'),
			'https://b.example/',
			true,
		],
		['an added link', run('site'), 'https://a.example/', link('site'), 'https://a.example/', true],
		['a removed link', link('site'), 'https://a.example/', run('site'), 'https://a.example/', true],
		[
			'a changed label',
			link('site'),
			'https://a.example/',
			link('page'),
			'https://a.example/',
			false,
		],
	])('tracks %s as Word 16 does', async (_name, before, beforeHref, after, afterHref, field) => {
		const original = await linked(run('See ') + before + run(' now.'), beforeHref);
		const revised = await linked(run('See ') + after + run(' now.'), afterHref);
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).toEqual([]);
		expect(listRevisions(result.model).map((revision) => revision.kind)).toContain('delete');
		expect(listRevisions(result.model).map((revision) => revision.kind)).toContain('insert');
		// A tracked change cannot hold a w:hyperlink, so a link wholly changed is a field in it.
		const xml = await (
			await JSZip.loadAsync(result.bytes)
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml.includes('HYPERLINK')).toBe(field);
		expect(linkedText(await resolve(result.bytes, 'accept'))).toBe(
			linkedText((await loadDocx(revised)).model),
		);
		expect(linkedText(await resolve(result.bytes, 'reject'))).toBe(
			linkedText((await loadDocx(original)).model),
		);
	});

	it('reads and edits tracked changes inside a hyperlink', async () => {
		const tracked = (kind: 'ins' | 'del', text: string) =>
			`<w:${kind} w:id="${kind === 'ins' ? 1 : 2}" w:author="A">${
				kind === 'del' ? `<w:r><w:delText>${text}</w:delText></w:r>` : run(text)
			}</w:${kind}>`;
		const bytes = await linked(
			run('See ') +
				`<w:hyperlink r:id="rIdL">${tracked('del', 'site')}${tracked('ins', 'page')}</w:hyperlink>`,
		);
		const loaded = await loadDocx(bytes);
		expect(listRevisions(loaded.model).map((revision) => revision.kind)).toEqual([
			'delete',
			'insert',
		]);
		expect(linkedText(await resolve(bytes, 'accept'))).toBe('See [page](https://a.example/)');
		expect(linkedText(await resolve(bytes, 'reject'))).toBe('See [site](https://a.example/)');
	});
});
