import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { drawingCopy, storyCopy } from './drawing-copy';
import { isModelledDrawing } from './placeholder-drawing';
import { createDocument, loadDocx, saveDocx, type InlineImage, type Paragraph } from './index';
import type { ShapeSpec } from './shape-model';

const copy = (image: InlineImage) => drawingCopy(image, 'c-', { picture: (held) => held });
const base = { relId: '', partName: '', contentType: '', widthPx: 100, heightPx: 50 };
const shape: ShapeSpec = {
	preset: 'ellipse',
	fill: { kind: 'solid', color: { kind: 'srgb', value: 'FFCC00', transforms: [] } },
	line: { fill: { kind: 'none' } },
	editable: true,
	textEditable: false,
};
const line = (text: string, extra: Partial<Paragraph['runs'][number]> = {}): Paragraph => ({
	type: 'paragraph',
	id: text,
	runs: [{ text, ...extra }],
});
const box = (...blocks: Paragraph[]): InlineImage => ({
	...base,
	drawingId: '7',
	unsupported: 'Text box',
	shape: { ...shape, editable: false, textBoxFrame: true },
	textBoxContent: { blocks },
});

describe('drawingCopy', () => {
	it('leaves behind what names a place in the file', () => {
		const source: InlineImage = {
			...box({ ...line('a', { commentIds: ['1'] }), numbering: { numId: 4, level: 0 } }),
			textBoxContent: {
				link: { id: 3, seq: 0 },
				blocks: [
					{ ...line('a', { commentIds: ['1'] }), numbering: { numId: 4, level: 0 } },
					line('gone', { revision: { kind: 'delete', author: 'A', id: '1' } } as never),
				],
			},
		};
		const before = structuredClone(source);
		const made = copy(source)!;
		expect(source).toEqual(before);
		expect(made).not.toHaveProperty('drawingId');
		expect(made.textBoxContent).not.toHaveProperty('link');
		expect(made.textBoxContent!.anchor).toBe('t');
		const [first] = made.textBoxContent!.blocks as Paragraph[];
		expect(first).toMatchObject({ id: expect.stringMatching(/^c-/), runs: [{ text: 'a' }] });
		expect(first).not.toHaveProperty('numbering');
		expect(first!.runs[0]).not.toHaveProperty('commentIds');
		expect(JSON.stringify(made)).not.toContain('gone');
	});

	it('is nothing when a part of the drawing cannot be written', () => {
		const smartArt = { ...base, unsupported: 'SmartArt' };
		expect(copy(box(line('', { image: smartArt })))).toBeUndefined();
		expect(copy({ ...base, unsupported: 'Shape', shape: { ...shape, editable: false } })).toBe(
			undefined,
		);
		const member = { xPx: 0, yPx: 0, widthPx: 10, heightPx: 10 };
		const group = (more: Partial<ShapeSpec>): InlineImage => ({
			...base,
			unsupported: 'Drawing object',
			shape: { preset: 'rect', groupChildren: [{ ...member, shape }], ...more },
		});
		expect(copy(group({}))).toBeDefined();
		expect(copy(group({ sourceOnly: true }))).toBeUndefined();
		expect(copy({ ...group({}), unsupported: 'Drawing canvas' })).toBeUndefined();
		const picture = { relId: 'rId1', partName: 'word/media/a.png', contentType: 'image/png' };
		expect(copy(group({ groupChildren: [{ ...member, picture }] }))).toBeUndefined();
	});

	it('writes the bend of WordArt that Word made, and reads it back', async () => {
		const bent = box(line('Bent'));
		bent.textBoxContent = {
			...bent.textBoxContent!,
			wordArt: { fill: 'solid' } as never,
			textWarp: { preset: 'textCanUp', guides: [] },
		};
		const made = copy(bent)!;
		// The look of it is in its paragraphs: the writer of this editor's own WordArt is not asked.
		expect(made.textBoxContent).not.toHaveProperty('wordArt');
		const model = createDocument();
		model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: '', image: made }] }];
		const { blocks } = (await loadDocx(await saveDocx(model))).model;
		const read = (blocks[0] as Paragraph).runs[0]!.image!.textBoxContent!;
		expect(read.textWarp?.preset).toBe('textCanUp');
		expect((read.blocks[0] as Paragraph).runs[0]!.text).toBe('Bent');
	});

	it("saves a copy of Word's chart with its own part, keeping the first", async () => {
		const source = readFileSync(path.join(import.meta.dirname, '__fixtures__/chart.docx'));
		const loaded = await loadDocx(source);
		const runs = (loaded.model.blocks as Paragraph[]).flatMap((block) => block.runs ?? []);
		const image = runs.find((run) => run.image?.chart)!.image!;
		expect(isModelledDrawing(image)).toBe(true);
		const made = copy(image)!;
		expect(made.chart).not.toHaveProperty('partName');
		const model = {
			...loaded.model,
			blocks: [
				...loaded.model.blocks,
				{ type: 'paragraph' as const, id: 'copy', runs: [{ text: '', image: made }] },
			],
		};
		const saved = await loadDocx(await loaded.save(model));
		const charts = (saved.model.blocks as Paragraph[])
			.flatMap((block) => block.runs ?? [])
			.flatMap((run) => run.image?.chart ?? []);
		expect(charts).toHaveLength(2);
		expect(charts[1]!.partName).not.toBe(charts[0]!.partName);
		expect(charts[1]!.chartSpace!.plotArea).toEqual(charts[0]!.chartSpace!.plotArea);
		const cut = { ...image, chart: { ...image.chart!, issues: [LIMITED] } };
		expect(copy(cut)).toBeUndefined();
	}, 30_000);

	it('writes the style, colours and rich text of a shape', async () => {
		const styled: ShapeSpec = {
			preset: 'rect',
			fillRef: { index: 3, color: { kind: 'scheme', value: 'accent4', transforms: [] } },
			fontColor: { kind: 'scheme', value: 'dk1', transforms: [] },
			editable: true,
			textEditable: false,
		};
		const image = {
			...base,
			unsupported: 'Shape',
			shape: styled,
			textBoxContent: { blocks: [line('x', { bold: true })] },
		};
		const model = createDocument();
		model.blocks = [line('', { image: copy(image)! })];
		const { model: saved } = await loadDocx(await saveDocx(model));
		const [paragraph] = saved.blocks as Paragraph[];
		const read = paragraph!.runs.find((run) => run.image)!.image!;
		expect(read.shape).toMatchObject({ fillRef: styled.fillRef, fontColor: styled.fontColor });
		expect(read.textBoxContent!.blocks).toMatchObject([{ runs: [{ text: 'x', bold: true }] }]);
	});
});

const LIMITED = { code: 'CHART_POINTS_LIMITED', message: '' } as never;

describe('storyCopy', () => {
	it('names the styles, lists, comments and changes of the document it goes to', () => {
		const source: Paragraph = {
			...line('a', {
				commentIds: ['1', '2'],
				style: 'Loud',
				revision: { kind: 'insert', author: 'A', id: '1' },
			}),
			style: 'Callout',
			numbering: { numId: 4, level: 1 },
		};
		const before = structuredClone(source);
		const [made] = storyCopy(
			[source, line('b', { noteReference: { kind: 'footnote', id: '1' } })],
			'n-',
			{
				picture: () => undefined,
				style: (kind, id) => (id === 'Loud' ? undefined : `${kind} ${id}`),
				list: (numId) => numId + 10,
				comment: (id) => (id === '2' ? 'c2' : undefined),
				revision: (id) => `r${id}`,
			},
		) as Paragraph[];
		expect(source).toEqual(before);
		expect(made).toMatchObject({
			id: expect.stringMatching(/^n-/),
			style: 'paragraph Callout',
			numbering: { numId: 14, level: 1 },
		});
		expect(made!.runs[0]).toMatchObject({ text: 'a', commentIds: ['c2'], revision: { id: 'r1' } });
		expect(made!.runs[0]).not.toHaveProperty('style');
	});

	it('leaves out a drawing that cannot be written and keeps the text', () => {
		let lost = 0;
		const [made] = storyCopy(
			[
				{
					...line('a'),
					runs: [{ text: 'a' }, { text: '', image: { ...base, unsupported: 'SmartArt' } }],
				},
			],
			'n-',
			{ picture: () => undefined },
			() => lost++,
		) as Paragraph[];
		expect(lost).toBe(1);
		expect(made!.runs.map(({ text }) => text).join('')).toBe('a');
		expect(made!.runs.some(({ image }) => image)).toBe(false);
	});
});
