import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';
import { describe, expect, it } from 'vitest';
import { contentTypeForPart, parseContentTypes } from '../../../../opc/content-types';
import { ensureContentTypeOverride } from '../../../../opc/package';
import {
	buildRelationshipsXml,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../../opc/relationships';
import { loadXlsx } from '../../../../xlsx/read/index';
import { duplicateSlide as duplicateToolSlide } from '../../../automation/tools/slide-tools';
import { duplicateSlide } from '../../builders/sdk/slide-operations';
import { Presentation } from '../../builders/sdk/Presentation';
import { SlideBuilder } from '../../builders/sdk/SlideBuilder';
import { PptxHandler } from '../../PptxHandler';
import type { ChartPptxElement, PptxSlide } from '../../types';
import { cloneSlide } from '../../utils/clone-utils';
import { at } from '../../../test-support/access';

const relationshipBase = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const chart = (slide: PptxSlide) =>
	slide.elements.find((element) => element.type === 'chart') as ChartPptxElement;
const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function sourceDeck(withDependencies = false): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PptxHandler.createBlank();
	const slide = createSlide('Blank')
		.setNotes('Original notes')
		.addText('Link')
		.addChart(
			'line',
			{
				categories: ['A', 'B', 'C'],
				series: [{ name: 'Series A', values: [0, 2, 3] }],
			},
			{ x: 60, y: 80, width: 700, height: 400 },
		);
	slide.addImage(
		'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=',
	);
	slide.addMedia('audio', 'data:audio/wav;base64,UklGRgQAAABXQVZF');
	data.slides.push(slide.build());
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	const slidePart = at(await slideParts(zip), 0);
	const slideXml = await zip.file(slidePart)!.async('string');
	const withLink = slideXml.replace('</a:rPr>', '<a:hlinkClick r:id="sourceLink42"/></a:rPr>');
	expect(withLink).not.toBe(slideXml);
	zip.file(slidePart, withLink);
	const relsPath = relationshipsPartFor(slidePart);
	const rels = parseRelationships(await zip.file(relsPath)!.async('string'));
	rels.set('sourceLink42', {
		id: 'sourceLink42',
		type: `${relationshipBase}hyperlink`,
		target: 'https://example.com/?x=1&y=2',
		mode: 'External',
	});
	zip.file(relsPath, buildRelationshipsXml(rels));
	if (!withDependencies) return zip.generateAsync({ type: 'uint8array' });

	// Add optional chart-owned parts to the native chart fixture. Their bytes
	// are opaque to duplication, including the embedded workbook package.
	const workbook = new JSZip();
	workbook.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
	);
	zip.file('ppt/embeddings/workbook1.xlsx', await workbook.generateAsync({ type: 'uint8array' }));
	zip.file(
		'ppt/charts/colors1.xml',
		'<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" id="10" meth="cycle"><a:srgbClr val="FF0000"/></cs:colorStyle>',
	);
	zip.file(
		'ppt/charts/style1.xml',
		'<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="10"/>',
	);
	zip.file(
		'ppt/charts/_rels/chart1.xml.rels',
		buildRelationshipsXml(
			new Map([
				[
					'book',
					{
						type: `${relationshipBase}package`,
						target: '../embeddings/workbook1.xlsx',
						mode: 'Internal',
					},
				],
				[
					'colors',
					{
						type: 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
						target: 'colors1.xml',
						mode: 'Internal',
					},
				],
				[
					'style',
					{
						type: 'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
						target: 'style1.xml',
						mode: 'Internal',
					},
				],
			]),
		),
	);
	for (const [path, type] of [
		[
			'ppt/embeddings/workbook1.xlsx',
			'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		],
		['ppt/charts/colors1.xml', 'application/vnd.ms-office.chartcolorstyle+xml'],
		['ppt/charts/style1.xml', 'application/vnd.ms-office.chartstyle+xml'],
	])
		await ensureContentTypeOverride(zip, path, type);
	return zip.generateAsync({ type: 'uint8array' });
}

/** The slide parts in deck order. A slide keeps its own id over a save, so the id does not tell. */
async function slideParts(zip: JSZip): Promise<string[]> {
	const part = 'ppt/presentation.xml';
	const relationships = parseRelationships(
		await zip.file(relationshipsPartFor(part))!.async('string'),
	);
	const xml = await zip.file(part)!.async('string');
	return [...xml.matchAll(/<p:sldId [^>]*r:id="([^"]+)"/gu)].map(([, id]) =>
		resolvePartPath(part, relationships.get(id!)!.target),
	);
}

async function relatedPart(zip: JSZip, part: string, type: string): Promise<string> {
	const relationships = parseRelationships(
		await zip.file(relationshipsPartFor(part))!.async('string'),
	);
	const relationship = [...relationships.values()].find((entry) =>
		entry.type.endsWith(`/${type}`),
	)!;
	expect(relationship, `${part}: ${type}`).toBeDefined();
	return resolvePartPath(part, relationship.target);
}

async function assertResolvedReferences(zip: JSZip, part: string): Promise<void> {
	const relationships = parseRelationships(
		await zip.file(relationshipsPartFor(part))?.async('string'),
	);
	const tree: unknown = new XMLParser({ ignoreAttributes: false }).parse(
		await zip.file(part)!.async('string'),
	);
	const visit = (node: unknown): void => {
		if (!node || typeof node !== 'object') return;
		for (const [key, value] of Object.entries(node)) {
			if (/^@_r:(?:id|embed|link)$/u.test(key))
				expect(relationships.has(String(value)), `${part}: ${value}`).toBe(true);
			else visit(value);
		}
	};
	visit(tree);
	const types = parseContentTypes(await zip.file('[Content_Types].xml')!.async('string'));
	for (const relationship of relationships.values()) {
		if (relationship.mode === 'External') continue;
		const target = resolvePartPath(part, relationship.target);
		expect(zip.file(target), target).not.toBeNull();
		expect(contentTypeForPart(types, target), target).toBeDefined();
	}
}

describe('duplicated slide package ownership', () => {
	it.each(['sdk', 'presentation', 'automation', 'editor-deep', 'editor-shallow'] as const)(
		'%s keeps chart, notes, images, media and hyperlinks resolved and independent',
		async (entry) => {
			const bytes = await sourceDeck();
			const presentation = await Presentation.load(buffer(bytes));
			const { handler, data } = presentation;
			const original = at(data.slides, 0);
			if (entry === 'presentation') presentation.duplicateSlide(0);
			else if (entry === 'automation') duplicateToolSlide({ pptxData: data }, { slideIndex: 0 });
			else if (entry === 'sdk') data.slides.push(duplicateSlide(original, 2));
			else
				data.slides.push({
					...(entry === 'editor-deep' ? cloneSlide(original) : original),
					id: 'editor-copy',
				});
			const clone = at(data.slides, 1);
			const saved = await handler.save(data.slides);
			const zip = await JSZip.loadAsync(saved);
			const [originalPart, clonePart] = (await slideParts(zip)) as [string, string];
			await assertResolvedReferences(zip, originalPart);
			await assertResolvedReferences(zip, clonePart);
			for (const type of ['chart', 'notesSlide', 'image', 'media']) {
				const sourcePart = await relatedPart(zip, originalPart, type);
				const clonedPart = await relatedPart(zip, clonePart, type);
				expect(clonedPart).not.toBe(sourcePart);
				if (type === 'notesSlide')
					expect(await relatedPart(zip, clonedPart, 'slide')).toBe(clonePart);
			}
			const cloneRels = parseRelationships(
				await zip.file(relationshipsPartFor(clonePart))!.async('string'),
			);
			expect([...cloneRels.values()].find((rel) => rel.type.endsWith('/hyperlink'))).toMatchObject({
				mode: 'External',
				target: 'https://example.com/?x=1&y=2',
			});
			expect(chart(clone).chartData!.chartPartPath).not.toBe(
				chart(original).chartData!.chartPartPath,
			);
			at(chart(clone).chartData!.series, 0).values[0] = 42;
			clone.notes = 'Clone notes';
			clone.isDirty = true;
			expect(at(chart(original).chartData!.series, 0).values[0]).toBe(0);
			const edited = await handler.save(data.slides);
			const reloaded = await new PptxHandler().load(buffer(edited));
			expect(at(chart(at(reloaded.slides, 0)).chartData!.series, 0).values).toEqual([0, 2, 3]);
			expect(at(chart(at(reloaded.slides, 1)).chartData!.series, 0).values).toEqual([42, 2, 3]);
			expect(reloaded.slides.map((slide) => slide.notes)).toEqual([
				'Original notes',
				'Clone notes',
			]);
			// Saving a copy again must not allocate another chart or notes part.
			expect(
				Object.keys((await JSZip.loadAsync(edited)).files).filter((path) =>
					/^ppt\/charts\/chart\d+\.xml$/u.test(path),
				),
			).toHaveLength(2);
		},
	);

	it('copies workbook, colors and style dependencies with content types and unchanged bytes', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await sourceDeck(true)));
		data.slides.push(duplicateSlide(at(data.slides, 0), 2));
		const zip = await JSZip.loadAsync(await handler.save(data.slides));
		const parts = await slideParts(zip);
		const sourceChart = await relatedPart(zip, at(parts, 0), 'chart');
		const clonedChart = await relatedPart(zip, at(parts, 1), 'chart');
		await assertResolvedReferences(zip, at(parts, 1));
		await assertResolvedReferences(zip, clonedChart);
		expect(await zip.file(clonedChart)!.async('string')).toBe(
			await zip.file(sourceChart)!.async('string'),
		);
		for (const type of ['package', 'chartColorStyle', 'chartStyle']) {
			const sourcePart = await relatedPart(zip, sourceChart, type);
			const clonedPart = await relatedPart(zip, clonedChart, type);
			expect(clonedPart).not.toBe(sourcePart);
			expect(await zip.file(clonedPart)!.async('uint8array')).toEqual(
				await zip.file(sourcePart)!.async('uint8array'),
			);
		}
	});

	it('uses a saved clone as the source of a later copy, not its ancestor', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await sourceDeck()));
		data.slides.push(duplicateSlide(at(data.slides, 0), 2));
		await handler.save(data.slides);
		at(chart(at(data.slides, 1)).chartData!.series, 0).values[0] = 12;
		at(data.slides, 1).isDirty = true;
		await handler.save(data.slides);
		data.slides.push(duplicateSlide(at(data.slides, 1), 3));
		at(chart(at(data.slides, 2)).chartData!.series, 0).values[0] = 24;
		at(data.slides, 2).isDirty = true;
		const bytes = await handler.save(data.slides);
		const loaded = await new PptxHandler().load(buffer(bytes));
		expect(loaded.slides.map((slide) => at(chart(slide).chartData!.series, 0).values[0])).toEqual([
			0, 12, 24,
		]);
		const zip = await JSZip.loadAsync(bytes);
		await assertResolvedReferences(zip, at(loaded.slides, 2).id);
	});

	it('preserves an untouched PowerPoint-authored chart byte for byte', async () => {
		const bytes = readFileSync(
			new URL('../../../__tests__/fixtures/e2e/chart-data-fidelity.pptx', import.meta.url),
		);
		const handler = new PptxHandler();
		const data = await handler.load(buffer(bytes));
		data.slides.push(duplicateSlide(at(data.slides, 0), data.slides.length + 1));
		const zip = await JSZip.loadAsync(await handler.save(data.slides));
		const parts = await slideParts(zip);
		const sourcePart = await relatedPart(zip, at(parts, 0), 'chart');
		const copiedPart = await relatedPart(zip, parts.at(-1)!, 'chart');
		expect(await zip.file(copiedPart)!.async('uint8array')).toEqual(
			await zip.file(sourcePart)!.async('uint8array'),
		);
		await assertResolvedReferences(zip, parts.at(-1)!);
		await assertResolvedReferences(zip, copiedPart);
	});

	it('gives a copied chart its own workbook, so editing either leaves the other alone', async () => {
		const bytes = readFileSync(
			new URL('../../../__tests__/fixtures/e2e/chart-data-fidelity.pptx', import.meta.url),
		);
		const handler = new PptxHandler();
		const data = await handler.load(buffer(bytes));
		const source = at(data.slides, 2);
		data.slides.push(duplicateSlide(source, data.slides.length + 1));
		const copy = data.slides.at(-1)!;
		await handler.save(data.slides);
		/** The numbers in the first sheet of the workbook each chart reads. */
		const workbooks = async (saved: ArrayBuffer) => {
			const zip = await JSZip.loadAsync(saved);
			const parts = await slideParts(zip);
			return Promise.all(
				[at(parts, 2), parts.at(-1)!].map(async (slide) => {
					const part = await relatedPart(zip, await relatedPart(zip, slide, 'chart'), 'package');
					const sheet = (await loadXlsx(await zip.file(part)!.async('uint8array'))).sheets[0]!;
					return [...sheet.rows.values()].flatMap((row) =>
						[...row.values()]
							.map((cell) => cell.value)
							.filter((value) => typeof value === 'number'),
					);
				}),
			);
		};
		at(chart(copy).chartData!.series, 0).values[0] = 4242;
		copy.isDirty = true;
		const [sourceBook, copyBook] = await workbooks(await handler.save(data.slides));
		expect(copyBook).toContain(4242);
		expect(sourceBook).not.toContain(4242);
		at(chart(source).chartData!.series, 0).values[0] = 777;
		source.isDirty = true;
		const [editedSource, keptCopy] = await workbooks(await handler.save(data.slides));
		expect(editedSource).toContain(777);
		expect(editedSource).not.toContain(4242);
		expect(keptCopy).toContain(4242);
		expect(keptCopy).not.toContain(777);
	});

	it('reserves copied media names before embedding new media in the same save', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await sourceDeck()));
		data.slides.push(duplicateSlide(at(data.slides, 0), 2));
		data.slides.push(new SlideBuilder(3).addImage('data:image/png;base64,AQID').build());
		const zip = await JSZip.loadAsync(await handler.save(data.slides));
		const parts = await slideParts(zip);
		const sourceImage = await relatedPart(zip, at(parts, 0), 'image');
		const clonedImage = await relatedPart(zip, at(parts, 1), 'image');
		const newImage = await relatedPart(zip, at(parts, 2), 'image');
		expect(newImage).not.toBe(clonedImage);
		expect(await zip.file(clonedImage)!.async('uint8array')).toEqual(
			await zip.file(sourceImage)!.async('uint8array'),
		);
		expect(await zip.file(newImage)!.async('uint8array')).toEqual(new Uint8Array([1, 2, 3]));
		await assertResolvedReferences(zip, at(parts, 2));
	});

	it('does not copy unrelated parts when a foreign blank slide has a colliding rId', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await sourceDeck()));
		const blank = await PptxHandler.createBlank({ initialSlideCount: 1 });
		const unrelated = at(blank.data.slides, 0);
		unrelated.id = 'unrelated-blank';
		unrelated.rId = at(data.slides, 0).rId;
		data.slides.push(unrelated);
		const zip = await JSZip.loadAsync(await handler.save(data.slides));
		const relationships = parseRelationships(
			await zip.file(relationshipsPartFor((await slideParts(zip)).at(-1)!))!.async('string'),
		);
		expect(
			[...relationships.values()].some(
				(relationship) =>
					relationship.type.endsWith('/chart') || relationship.type.endsWith('/notesSlide'),
			),
		).toBe(false);
		expect(
			Object.keys(zip.files).filter((path) => /^ppt\/charts\/chart\d+\.xml$/u.test(path)),
		).toHaveLength(1);
	});

	it('duplicates an authored chart before its first save without sharing data', async () => {
		const { handler, data, createSlide } = await PptxHandler.createBlank();
		data.slides.push(
			createSlide()
				.setNotes('Notes')
				.addChart('line', { categories: ['A'], series: [{ name: 'One', values: [1] }] })
				.build(),
		);
		data.slides.push(duplicateSlide(at(data.slides, 0), 2));
		at(chart(at(data.slides, 1)).chartData!.series, 0).values[0] = 2;
		const bytes = await handler.save(data.slides);
		const loaded = await new PptxHandler().load(buffer(bytes));
		expect(loaded.slides.map((slide) => at(chart(slide).chartData!.series, 0).values[0])).toEqual([
			1, 2,
		]);
		expect(chart(at(loaded.slides, 0)).chartData!.chartPartPath).not.toBe(
			chart(at(loaded.slides, 1)).chartData!.chartPartPath,
		);
	});
});
