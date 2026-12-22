import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { ChartObject, DrawingAnchor } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';

const fixture = (name: string) =>
	new Uint8Array(readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', name)));
const anchor: DrawingAnchor = {
	from: { row: 1, col: 1, rowOffset: 0, colOffset: 0 },
	to: { row: 10, col: 6, rowOffset: 0, colOffset: 0 },
};
const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	),
	(c) => c.charCodeAt(0),
);
const partText = async (bytes: Uint8Array, name: string) =>
	(await JSZip.loadAsync(bytes)).file(name)?.async('text');

describe('charts and pictures', () => {
	it('saves editable WordArt, then patches the text and outline after reopening', async () => {
		const workbook = createWorkbook();
		const value = {
			text: 'Sales',
			style: {
				fill: '1769A5',
				outline: '103D63',
				gradient: { end: 'B7DDF5', angle: 16200000 },
				warp: { preset: 'textArchUp', guides: [{ name: 'adj', formula: 'val 10800000' }] },
			},
		};
		const position: DrawingAnchor = { from: anchor.from, ext: { cx: 2100000, cy: 600000 } };
		createEditSession(workbook).addWordArt(0, position, value);
		const original = await saveXlsx(workbook);
		expect(await partText(original, 'xl/drawings/drawing1.xml')).toContain('a:gradFill');
		const loaded = await loadXlsx(original);
		expect(loaded.sheets[0]?.drawings[0]).toMatchObject({
			shape: { text: { text: 'Sales' }, wordArt: value.style },
		});
		const edit = createEditSession(loaded);
		edit.editWordArt(0, 0, {
			text: 'Revenue & costs',
			style: {
				fill: 'FFFFFF',
				outline: '222222',
				shadow: '45460D',
				warp: { preset: 'textWave1', guides: [] },
			},
		});
		const saved = await saveXlsx(loaded);
		expect(await partText(saved, 'xl/drawings/drawing1.xml')).toContain('Revenue &amp; costs');
		expect((await loadXlsx(saved)).sheets[0]?.drawings[0]).toMatchObject({
			shape: {
				text: { text: 'Revenue & costs' },
				wordArt: {
					fill: 'FFFFFF',
					outline: '222222',
					shadow: '45460D',
					warp: { preset: 'textWave1', guides: [] },
				},
			},
		});
		edit.undo();
		expect(loaded.sheets[0]?.drawings[0]).toMatchObject({ shape: { text: { text: 'Sales' } } });
		edit.editWordArt(0, 0, { text: 'Sales', style: { fill: '1769A5' } });
		expect(await partText(await saveXlsx(loaded), 'xl/drawings/drawing1.xml')).not.toContain(
			'prstTxWarp',
		);
	});

	it('round-trips a solid theme colour in WordArt', async () => {
		const workbook = createWorkbook();
		const darker = [{ name: 'lumMod', value: '75000' }];
		const fillColor = { kind: 'scheme' as const, value: 'accent2', transforms: darker };
		createEditSession(workbook).addWordArt(
			0,
			{ from: anchor.from, ext: { cx: 2100000, cy: 600000 } },
			{ text: 'Sales', style: { fill: 'C55A11', fillColor } },
		);
		const saved = await saveXlsx(workbook);
		const name = 'xl/drawings/drawing1.xml';
		const source = (await partText(saved, name))!;
		expect(source).toContain('<a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr>');
		const loaded = await loadXlsx(saved);
		const styleOf = (workbookRead: typeof loaded) => {
			const [drawing] = workbookRead.sheets[0]!.drawings;
			return drawing?.kind === 'unsupported' ? drawing.shape?.wordArt : undefined;
		};
		expect(styleOf(loaded)?.fillColor).toEqual(fillColor);
		// An outline leaves the theme colour as it is; a plain colour replaces it.
		const session = createEditSession(loaded);
		session.editWordArt(0, 0, {
			text: 'Sales',
			style: { ...styleOf(loaded)!, outline: '222222' },
		});
		expect(await partText(await saveXlsx(loaded), name)).toContain('val="accent2"');
		session.editWordArt(0, 0, { text: 'Sales', style: { fill: 'C00000' } });
		expect(await partText(await saveXlsx(loaded), name)).not.toContain('schemeClr');
		// In another font it is Excel's own, and stays as it is.
		const zip = await JSZip.loadAsync(saved);
		zip.file(name, source.replace('typeface="Arial"', 'typeface="Impact"'));
		const foreign = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		expect(styleOf(foreign)).toBeUndefined();
	});

	it('does not offer WordArt with a line break for editing, and keeps the break', async () => {
		const workbook = createWorkbook();
		createEditSession(workbook).addWordArt(
			0,
			{ from: anchor.from, ext: { cx: 2100000, cy: 600000 } },
			{ text: 'Summer', style: { fill: '1769A5' } },
		);
		const saved = await saveXlsx(workbook);
		const name = 'xl/drawings/drawing1.xml';
		const zip = await JSZip.loadAsync(saved);
		zip.file(name, (await partText(saved, name))!.replace('</a:r></a:p>', '</a:r><a:br/></a:p>'));
		const loaded = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		const [drawing] = loaded.sheets[0]!.drawings;
		expect(drawing?.kind === 'unsupported' && drawing.shape?.wordArt).toBeUndefined();
		expect(await partText(await saveXlsx(loaded), name)).toContain('<a:br/>');
	});

	it('recolours WordArt from Excel in its own font, size, outline width and shadow', async () => {
		const workbook = createWorkbook();
		createEditSession(workbook).addWordArt(
			0,
			{ from: anchor.from, ext: { cx: 2100000, cy: 600000 } },
			{ text: 'Sales', style: { fill: '1769A5', outline: '103D63', shadow: '45460D' } },
		);
		const saved = await saveXlsx(workbook);
		const name = 'xl/drawings/drawing1.xml';
		const zip = await JSZip.loadAsync(saved);
		const source = (await partText(saved, name))!
			.replace('typeface="Arial"', 'typeface="Impact"')
			.replace('sz="3000"', 'sz="4800" i="1"')
			.replace('<a:ln w="12700">', '<a:ln w="28575">')
			.replace('dist="38100"', 'dist="50800"')
			.replace('<a:srgbClr val="45460D">', '<a:srgbClr val="45460D"><a:lumMod val="50000"/>');
		zip.file(name, source);
		const loaded = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		const session = createEditSession(loaded);
		session.editWordArt(0, 0, {
			text: 'Sales',
			style: { fill: 'C00000', outline: '103D63', shadow: '333333' },
		});
		expect(loaded.sheets[0]!.drawings[0]).toMatchObject({
			shape: { text: { paragraphs: [{ runs: [{ sizePt: 48, typeface: 'Impact' }] }] } },
		});
		const xml = (await partText(await saveXlsx(loaded), name))!;
		for (const kept of ['typeface="Impact"', 'sz="4800"', 'i="1"', 'w="28575"', 'dist="50800"'])
			expect(xml).toContain(kept);
		expect(xml).toContain('val="C00000"');
		expect(xml).toContain('val="333333"');
		expect(xml).not.toContain('val="45460D"');
		expect(xml).not.toContain('lumMod');
		expect(xml).toContain('<a:alpha');
	});

	it('leaves multi-stop WordArt in another font or with other effects as it is', async () => {
		const workbook = createWorkbook();
		const srgb = (value: string) => ({ kind: 'srgb' as const, value, transforms: [] });
		const style = {
			fill: '1769A5',
			gradient: {
				end: 'B7DDF5',
				angle: 5400000,
				stops: ['1769A5', 'FFFFFF', 'B7DDF5'].map((value, i) => ({
					position: i * 50000,
					color: srgb(value),
				})),
			},
		};
		createEditSession(workbook).addWordArt(
			0,
			{ from: anchor.from, ext: { cx: 2100000, cy: 600000 } },
			{ text: 'Sales', style },
		);
		const saved = await saveXlsx(workbook);
		const name = 'xl/drawings/drawing1.xml';
		const read = async (edit: (xml: string) => string) => {
			const zip = await JSZip.loadAsync(saved);
			zip.file(name, edit((await partText(saved, name))!));
			const [drawing] = (await loadXlsx(await zip.generateAsync({ type: 'uint8array' }))).sheets[0]!
				.drawings;
			return drawing?.kind === 'unsupported' ? drawing.shape?.wordArt : undefined;
		};
		expect(await read((xml) => xml)).toEqual(style);
		expect(await read((xml) => xml.replace('typeface="Arial"', 'typeface="Impact"'))).toBe(
			undefined,
		);
		expect(
			await read((xml) =>
				xml.replace('<a:latin', '<a:effectLst><a:glow rad="1"/></a:effectLst><a:latin'),
			),
		).toBeUndefined();
		// WordArt is drawn centred.
		expect(await read((xml) => xml.replace('algn="ctr"', 'algn="l"'))).toBeUndefined();
		expect(await read((xml) => xml.replace('<a:pPr algn="ctr"/>', ''))).toBeUndefined();
	});

	it('adds a chart and a picture to a new workbook that survive a round trip', async () => {
		const wb = createWorkbook();
		const s = createEditSession(wb, { recalc: false });
		s.setRangeValues(0, { row: 0, col: 0 }, [
			['a', 1],
			['b', 2],
		]);
		const index = s.addChart(0, {
			anchor,
			chartType: 'column',
			title: 'Sales',
			showLegend: true,
			series: [
				{
					valuesRef: 'Sheet1!$B$1:$B$2',
					categoriesRef: 'Sheet1!$A$1:$A$2',
					categories: [],
					values: [],
				},
			],
		});
		expect(index).toBe(0);
		expect(s.undoLabel()).toBe('Insert chart');
		const svg = new TextEncoder().encode(
			'<svg xmlns="http://www.w3.org/2000/svg"><path d="m0 0 1 1"/></svg>',
		);
		const image = s.addImage(0, PNG, 'image/png', anchor, 'Logo', svg);
		expect(image.partName).toBe('xl/media/image1.png');
		expect(image.svgPartName).toBe('xl/media/image1.svg');
		const bytes = await saveXlsx(wb);
		const back = await loadXlsx(bytes);
		const kinds = back.sheets[0]?.drawings.map((d) => d.kind);
		expect(kinds).toEqual(['chart', 'image']);
		expect(back.sheets[0]?.drawings[1]).toMatchObject({ svgPartName: 'xl/media/image1.svg' });
		const zip = await JSZip.loadAsync(bytes);
		expect(await zip.file('xl/media/image1.png')?.async('uint8array')).toEqual(PNG);
		expect(await zip.file('xl/media/image1.svg')?.async('uint8array')).toEqual(svg);
		expect(await partText(bytes, 'xl/drawings/drawing1.xml')).toContain('asvg:svgBlip');
		s.undo();
		expect(wb.sheets[0]?.drawings.length).toBe(1);
	});

	it('patches a loaded chart part in place, keeping unmodelled detail', async () => {
		const source = fixture('excel-features.xlsx');
		const wb = await loadXlsx(source);
		const sheetIndex = wb.sheets.findIndex((sh) => sh.drawings.some((d) => d.kind === 'chart'));
		const sheet = wb.sheets[sheetIndex];
		if (!sheet) throw new Error('no chart in fixture');
		const index = sheet.drawings.findIndex((d) => d.kind === 'chart');
		const chart = sheet.drawings[index] as ChartObject;
		const part = chart.partName ?? '';
		const s = createEditSession(wb, { recalc: false });
		s.updateChart(sheetIndex, index, { title: 'Renamed chart', showLegend: false });
		expect((sheet.drawings[index] as ChartObject).partName).toBe(part);
		const bytes = await saveXlsx(wb);
		const before = (await partText(source, part)) ?? '';
		const after = (await partText(bytes, part)) ?? '';
		expect(after).toContain('Renamed chart');
		expect(after).not.toContain('<c:legend>');
		// Styling the model does not carry (text properties, axis formatting) is still there.
		const plot = (xml: string) => /<c:plotArea>[\s\S]*<\/c:plotArea>/.exec(xml)?.[0];
		expect(plot(before)).toBeDefined();
		expect(plot(after)).toBe(plot(before));
		const back = await loadXlsx(bytes);
		const reread = back.sheets[sheetIndex]?.drawings[index] as ChartObject;
		expect(reread.title).toBe('Renamed chart');
		expect(reread.showLegend).toBe(false);
		// A type change regenerates the part under the same name.
		s.updateChart(sheetIndex, index, { chartType: 'line' });
		const line = await loadXlsx(await saveXlsx(wb));
		expect((line.sheets[sheetIndex]!.drawings[index] as ChartObject).chartType).toBe('line');
	});
});
