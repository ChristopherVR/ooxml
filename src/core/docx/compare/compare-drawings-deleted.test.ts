import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, type DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { saveDocx } from '../save';
import { COMPARE_OPTIONS, texts } from '../test-support/compare-docs';
import { groupDrawing, picturePackage } from '../test-support/picture-package';
import { compareDocuments } from './compare';

function boxDocument(text?: string) {
	const model = createDocument();
	model.blocks = [
		{
			type: 'paragraph',
			id: 'outer',
			runs: [
				{ text: 'Label kept here' },
				...(text === undefined
					? []
					: [
							{
								text: '',
								image: {
									relId: '',
									partName: '',
									contentType: 'application/octet-stream',
									widthPx: 192,
									heightPx: 96,
									textBoxEditable: true,
									textBoxText: [text],
									textBoxContent: {
										blocks: [{ type: 'paragraph' as const, id: 'story', runs: [{ text }] }],
									},
								},
							},
						]),
			],
		},
	];
	return saveDocx(model);
}

const boxTexts = (model: DocumentModel) =>
	model.blocks.flatMap((block) =>
		block.type === 'paragraph'
			? block.runs.flatMap((run) => texts(run.image?.textBoxContent?.blocks ?? []))
			: [],
	);

async function resolve(bytes: Uint8Array, mode: 'accept' | 'reject') {
	const loaded = await loadDocx(bytes);
	const model =
		mode === 'accept' ? acceptAllRevisions(loaded.model) : rejectAllRevisions(loaded.model);
	return loadDocx(await loaded.save(model));
}

/** The document XML of a package, and whether every picture it names is in the package. */
async function pictures(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
	const embedded = [...xml.matchAll(/r:embed="([^"]+)"/g)].map((match) => match[1]);
	const resolved = embedded.every((id) => {
		const target = new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`).exec(rels)?.[1];
		return target !== undefined && zip.file('word/' + target) !== null;
	});
	return { xml, embedded: embedded.length, resolved };
}

describe('compareDocuments drawings deleted from the original', () => {
	for (const compareTextBoxes of [true, false])
		it(`keeps a deleted text box as a tracked deletion (text boxes ${compareTextBoxes ? 'on' : 'off'})`, async () => {
			const result = await compareDocuments(
				await boxDocument('Box going away'),
				await boxDocument(),
				{ ...COMPARE_OPTIONS, compareTextBoxes },
			);
			expect(result.warnings).toEqual([]);
			expect(result.notCompared.includes('textBoxes')).toBe(!compareTextBoxes);
			expect(listRevisions(result.model).map((revision) => revision.kind)).toEqual(['delete']);
			expect(boxTexts((await resolve(result.bytes, 'accept')).model)).toEqual([]);
			expect(boxTexts((await resolve(result.bytes, 'reject')).model)).toEqual(['Box going away']);
		});

	it('replaces a changed group with its pictures as a deletion and an insertion', async () => {
		const group = groupDrawing();
		const original = await picturePackage(`<w:p><w:r><w:t>Group </w:t></w:r>${group}</w:p>`);
		const revised = await picturePackage(
			`<w:p><w:r><w:t>Group </w:t></w:r>${group.replace('>Hello<', '>Bye<')}</w:p>`,
		);
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.warnings).toEqual([]);
		expect(result.notCompared).not.toContain('textBoxes');
		expect(listRevisions(result.model).map((revision) => revision.kind)).toEqual([
			'delete',
			'insert',
		]);
		const compared = await pictures(result.bytes);
		expect(compared.embedded).toBe(2);
		expect(compared.resolved).toBe(true);
		for (const [mode, text, gone] of [
			['accept', 'Bye', 'Hello'],
			['reject', 'Hello', 'Bye'],
		] as const) {
			const loaded = await resolve(result.bytes, mode);
			const saved = await pictures(await loaded.save(loaded.model));
			expect(saved.xml).toContain(`>${text}<`);
			expect(saved.xml).not.toContain(`>${gone}<`);
			expect(saved.embedded).toBe(1);
			expect(saved.resolved).toBe(true);
		}
	});
});
