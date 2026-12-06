import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocxChart } from './chart-model';
import type { DocxDiagram } from './diagram';
import { loadDocx } from './index';
import type { InlineImage } from './inline-model';
import { placeholderDrawingKind } from './placeholder-drawing';

const fixture = (name: string) =>
	new Uint8Array(readFileSync(path.join(import.meta.dirname, '__fixtures__', name)));

const drawing = (extra: Partial<InlineImage>): InlineImage => ({
	relId: '',
	partName: '',
	contentType: 'application/octet-stream',
	widthPx: 100,
	heightPx: 80,
	...extra,
});

const chart = (extra: Partial<DocxChart>): DocxChart => ({
	placement: 'inline',
	notice: '',
	issues: [],
	...extra,
});

const diagram = (extra: Partial<DocxDiagram>): DocxDiagram => ({
	placement: 'inline',
	extentEmu: { width: 952500, height: 762000 },
	relationshipIds: {},
	parts: {},
	hostRelationships: {},
	nodes: [],
	rendering: 'placeholder',
	notice: '',
	issues: [],
	...extra,
});

const placeholderNotice = (warnings: string[]) =>
	warnings.find((text) => text.includes('labeled placeholder'));

describe('placeholderDrawingKind', () => {
	it('names nothing for drawings a view draws', () => {
		const space = { plotArea: { groups: [{}] } } as unknown as NonNullable<DocxChart['chartSpace']>;
		expect(
			placeholderDrawingKind(
				drawing({ unsupported: 'Chart', chart: chart({ chartSpace: space }) }),
			),
		).toBeUndefined();
		expect(
			placeholderDrawingKind(
				drawing({ unsupported: 'Text box', shape: { preset: 'rect' }, textBoxText: ['A'] }),
			),
		).toBeUndefined();
		expect(
			placeholderDrawingKind(
				drawing({
					unsupported: 'SmartArt',
					diagram: diagram({ nodes: [{ id: '1', text: 'Plan' }] as DocxDiagram['nodes'] }),
				}),
			),
		).toBeUndefined();
		expect(placeholderDrawingKind(drawing({ partName: 'word/media/image1.png' }))).toBeUndefined();
	});

	it('names what nothing draws', () => {
		expect(placeholderDrawingKind(drawing({ unsupported: 'Chart', chart: chart({}) }))).toBe(
			'Chart',
		);
		expect(placeholderDrawingKind(drawing({ unsupported: 'SmartArt', diagram: diagram({}) }))).toBe(
			'SmartArt',
		);
		expect(placeholderDrawingKind(drawing({ unsupported: 'Text box', textBoxText: ['A'] }))).toBe(
			'Text box',
		);
		expect(placeholderDrawingKind(drawing({ unsupported: 'Drawing object' }))).toBe(
			'Drawing object',
		);
	});
});

describe('the placeholder load notice', () => {
	it('is not given for charts the painter draws', async () => {
		for (const name of ['chart.docx', 'chart-families.docx']) {
			const { model } = await loadDocx(fixture(name));
			expect(placeholderNotice(model.warnings)).toBeUndefined();
		}
	});

	it('names a chart whose part is missing', async () => {
		const zip = await JSZip.loadAsync(fixture('chart.docx'));
		for (const name of Object.keys(zip.files))
			if (/^word\/charts\/chart\d+\.xml$/u.test(name)) zip.remove(name);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(placeholderNotice(model.warnings)).toBe(
			'Chart content cannot be drawn and is shown as a labeled placeholder; it is saved unchanged.',
		);
	});

	it('is not given for SmartArt drawn from its saved layout', async () => {
		const { model } = await loadDocx(fixture('smartart.docx'));
		expect(placeholderNotice(model.warnings)).toBeUndefined();
	});
});
