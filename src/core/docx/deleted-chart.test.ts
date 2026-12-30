import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	buildRelationshipsXml,
	parseContentTypes,
	parseRelationships,
	RELATIONSHIP_TYPES,
} from '../opc/index';
import { acceptAllRevisions, chartsIn, loadDocx, type DocumentModel } from './index';

const fixture = readFileSync(
	path.join(import.meta.dirname, '__fixtures__/word-corpus/12-chart.docx'),
);
const body = 'word/document.xml';
const links = 'word/_rels/document.xml.rels';
const chart = 'word/charts/chart1.xml';
const chartLinks = 'word/charts/_rels/chart1.xml.rels';
const workbook = 'word/embeddings/Microsoft_Excel_Worksheet.xlsx';
const children = [workbook, 'word/charts/style1.xml', 'word/charts/colors1.xml'];
const parts = [chart, chartLinks, ...children];
const types = '[Content_Types].xml';
const xml = (zip: JSZip, name: string) => zip.file(name)!.async('string');

async function withFixture(edit: (zip: JSZip) => Promise<void>) {
	const zip = await JSZip.loadAsync(fixture);
	await edit(zip);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

function edited(base: DocumentModel, remove = true) {
	const model = structuredClone(base);
	for (const block of model.blocks) {
		if (block.type !== 'paragraph') continue;
		if (remove) block.runs = block.runs.filter((r) => r.image?.chart?.id !== '636219589');
	}
	const first = model.blocks[0]!;
	if (first.type === 'paragraph') first.runs.unshift({ text: 'A separate edit.' });
	return model;
}

async function kept(zip: JSZip, names: string[]) {
	const before = await JSZip.loadAsync(fixture);
	for (const name of names)
		expect(await zip.file(name)?.async('uint8array'), name).toEqual(
			await before.file(name)!.async('uint8array'),
		);
}

async function gone(bytes: Uint8Array, removed = parts) {
	const zip = await JSZip.loadAsync(bytes);
	expect(await xml(zip, body)).not.toContain('r:id="rId5"');
	expect(parseRelationships(await xml(zip, links)).has('rId5')).toBe(false);
	const overrides = parseContentTypes(await xml(zip, types)).overrides;
	for (const name of removed) {
		expect(zip.file(name), name).toBeNull();
		expect(overrides.has('/' + name), name).toBe(false);
	}
	return zip;
}

async function secondDrawing(zip: JSZip, id: string) {
	const original = await xml(zip, body);
	const drawing = original
		.match(/<w:drawing>[\s\S]*?<\/w:drawing>/)![0]
		.replace('r:id="rId5"', 'r:id="' + id + '"')
		.replace('636219589', '636219590')
		.replace('Chart 1', 'Chart 2')
		.replace('00090F51', '00090F52')
		.replace('6BB4045D', '6BB4045E');
	zip.file(body, original.replace('<w:sectPr', '<w:p><w:r>' + drawing + '</w:r></w:p><w:sectPr'));
}

async function addLink(zip: JSZip, target: string) {
	zip.file(
		links,
		(await xml(zip, links)).replace(
			'</Relationships>',
			'<Relationship Id="rId8" Type="' +
				RELATIONSHIP_TYPES.chart +
				'" Target="' +
				target +
				'"/></Relationships>',
		),
	);
}

describe('saving after a chart was deleted', () => {
	it('removes the chart, relationships, workbook and styles and can undo after saving', async () => {
		const doc = await loadDocx(fixture);
		const bytes = await doc.save(edited(doc.model));
		await gone(bytes);
		expect(chartsIn((await loadDocx(bytes)).model.blocks)).toHaveLength(0);
		const restored = await doc.save(edited(doc.model, false));
		await kept(await JSZip.loadAsync(restored), parts);
		expect(chartsIn((await loadDocx(restored)).model.blocks)[0]?.workbookPartName).toBe(workbook);
		expect(await doc.save(doc.model)).toEqual(new Uint8Array(fixture));
	});

	it('keeps the workbook and styles owned by a second chart', async () => {
		const doc = await withFixture(async (zip) => {
			await secondDrawing(zip, 'rId8');
			await addLink(zip, 'charts/chart2.xml');
			zip.file('word/charts/chart2.xml', await xml(zip, chart));
			zip.file('word/charts/_rels/chart2.xml.rels', await xml(zip, chartLinks));
			zip.file(
				types,
				(await xml(zip, types)).replace(
					'</Types>',
					'<Override PartName="/word/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>',
				),
			);
		});
		expect(chartsIn(doc.model.blocks)).toHaveLength(2);
		const bytes = await doc.save(edited(doc.model));
		const zip = await gone(bytes, [chart, chartLinks]);
		await kept(zip, children);
		expect(chartsIn((await loadDocx(bytes)).model.blocks)).toMatchObject([
			{ partName: 'word/charts/chart2.xml', workbookPartName: workbook },
		]);
	});

	it.each(['rId5', 'rId8'])('keeps a second drawing of the same chart through %s', async (id) => {
		const doc = await withFixture(async (zip) => {
			await secondDrawing(zip, id);
			if (id === 'rId8') await addLink(zip, 'charts/chart1.xml');
		});
		const bytes = await doc.save(edited(doc.model));
		const zip = await JSZip.loadAsync(bytes);
		await kept(zip, parts);
		expect(parseRelationships(await xml(zip, links)).has('rId5')).toBe(id === 'rId5');
		expect(chartsIn((await loadDocx(bytes)).model.blocks)).toMatchObject([
			{ workbookPartName: workbook },
		]);
	});

	it('leaves unrelated orphans, old unused links and their targets in place', async () => {
		const doc = await withFixture(async (zip) => {
			await addLink(zip, 'charts/unused.xml');
			// An attribute matching an unused relationship id is not evidence of a chart link.
			zip.file(body, (await xml(zip, body)).replace('name="Chart 1"', 'name="rId8"'));
			zip.file('word/charts/unused.xml', '<unused/>');
			zip.file('word/embeddings/unrelated.xlsx', 'unrelated');
		});
		const zip = await gone(await doc.save(edited(doc.model)));
		expect(parseRelationships(await xml(zip, links)).get('rId8')?.target).toBe('charts/unused.xml');
		expect(await xml(zip, 'word/charts/unused.xml')).toBe('<unused/>');
		expect(await xml(zip, 'word/embeddings/unrelated.xlsx')).toBe('unrelated');
	});

	it('counts a different part pointing to the workbook, even with different casing', async () => {
		const doc = await withFixture(async (zip) => {
			zip.file('customXml/item1.xml', '<a/>');
			zip.file(
				'customXml/_rels/item1.xml.rels',
				buildRelationshipsXml(
					new Map([
						[
							'rId5',
							{
								type: RELATIONSHIP_TYPES.package,
								target: '/' + workbook.toUpperCase(),
								mode: 'Internal',
							},
						],
					]),
				),
			);
		});
		const zip = await gone(
			await doc.save(edited(doc.model)),
			parts.filter((p) => p !== workbook),
		);
		await kept(zip, [workbook]);
	});

	it('does not follow external chart links or remove unknown targets', async () => {
		const doc = await withFixture(async (zip) => {
			const rels = parseRelationships(await xml(zip, chartLinks));
			rels.get('rId3')!.mode = 'External';
			rels.get('rId2')!.type = 'urn:custom';
			zip.file(chartLinks, buildRelationshipsXml(rels));
		});
		const zip = await gone(await doc.save(edited(doc.model)), [
			chart,
			chartLinks,
			'word/charts/style1.xml',
		]);
		await kept(zip, [workbook, 'word/charts/colors1.xml']);
	});

	it('waits for a tracked deletion to be accepted', async () => {
		const doc = await withFixture(async (zip) => {
			zip.file(
				body,
				(await xml(zip, body)).replace(
					/<w:r><w:rPr><w:noProof\/><\/w:rPr><w:drawing>[\s\S]*?<\/w:drawing><\/w:r>/,
					'<w:del w:id="9" w:author="A">$&</w:del>',
				),
			);
		});
		const pending = await doc.save(edited(doc.model, false));
		await kept(await JSZip.loadAsync(pending), parts);
		const reopened = await loadDocx(pending);
		await gone(await reopened.save(acceptAllRevisions(reopened.model)));
	});

	it('preserves all parts if relationships elsewhere cannot be read', async () => {
		const doc = await withFixture(async (zip) => {
			zip.file('customXml/item1.xml', '<a/>');
			zip.file('customXml/_rels/item1.xml.rels', '<Relationships><broken');
		});
		const zip = await JSZip.loadAsync(await doc.save(edited(doc.model)));
		await kept(zip, parts);
		expect(parseRelationships(await xml(zip, links)).has('rId5')).toBe(true);
	});
});
