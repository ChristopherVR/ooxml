/** The connector lines of a hierarchy after an edit, and in the drawing a save writes. */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../PptxHandler';
import type { PptxSmartArtDrawingShape, SmartArtPptxElement } from '../types';
import { listBuiltinSmartArtLayouts } from './smartart-builtin-layouts/index';
import { textSmartArtData } from './smartart-builtin-layouts/text-layout';
import { isSmartArtConnectorLine } from './smartart-connector-lines';
import { relayoutSmartArt } from './smartart-relayout';

const FRAME = { width: 640, height: 360 };

function hierarchy(title = 'Hierarchy') {
	const { id } = listBuiltinSmartArtLayouts().find((entry) => entry.title === title)!;
	return textSmartArtData(
		[
			{ text: 'Lead', level: 0 },
			{ text: 'Design', level: 1 },
			{ text: 'Build', level: 1 },
		],
		id,
		'x',
	)!;
}
const lines = (shapes: readonly PptxSmartArtDrawingShape[] | undefined) =>
	(shapes ?? []).filter(isSmartArtConnectorLine);

describe('SmartArt connector lines', () => {
	it('draws a line to each child behind the shapes, unfilled', () => {
		const data = hierarchy();
		const shapes = relayoutSmartArt(data, FRAME.width, FRAME.height);
		const drawn = lines(shapes);
		expect(drawn).toHaveLength(2);
		expect(shapes.slice(0, 2)).toEqual(drawn);
		expect(drawn.map(({ connector }) => connector?.nodeId)).toEqual(
			data.nodes.slice(1).map(({ id }) => id),
		);
		for (const line of drawn) {
			expect(line).toMatchObject({ shapeType: 'custom', fillNone: true });
			expect(line.customGeometryPaths?.[0]?.segments.length).toBeGreaterThan(1);
		}
	});

	it('leaves them out once a shape was moved by hand, and where there is no hierarchy', () => {
		const data = hierarchy();
		const nodes = data.nodes.map((node, index) =>
			index === 1 ? { ...node, customLayout: { scaleX: 1.2 } } : node,
		);
		expect(lines(relayoutSmartArt({ ...data, nodes }, FRAME.width, FRAME.height))).toEqual([]);
		expect(
			lines(relayoutSmartArt(hierarchy('Basic Block List'), FRAME.width, FRAME.height)),
		).toEqual([]);
	});

	it('saves them bound to their transitions and reads them back', async () => {
		const { handler, createSlide } = await PptxHandler.create({ title: 'Lines' });
		const slide = createSlide('Blank').build();
		const data = hierarchy();
		slide.elements.push({
			type: 'smartArt',
			id: 'sa-1',
			x: 40,
			y: 40,
			...FRAME,
			smartArtData: { ...data, drawingShapes: relayoutSmartArt(data, FRAME.width, FRAME.height) },
		} as SmartArtPptxElement);
		const zip = await JSZip.loadAsync(await handler.save([slide]));
		const part = async (kind: string) => {
			const name = Object.keys(zip.files).find((entry) =>
				new RegExp(`^ppt/diagrams/${kind}\\d+\\.xml$`, 'u').test(entry),
			);
			return (await zip.file(name!)?.async('string')) ?? '';
		};
		const [drawing, model] = [await part('drawing'), await part('data')];
		const drawn = [
			...drawing.matchAll(/<dsp:sp modelId="([^"]+)">(?:(?!<\/dsp:sp>).)*<a:custGeom>/gsu),
		].map((match) => match[1]!);
		expect(drawn).toHaveLength(2);
		const pointOf = (id: string | undefined) =>
			model.split('<dgm:pt ').find((text) => text.startsWith(`modelId="${id}"`)) ?? '';
		for (const id of drawn) {
			const transition = /presAssocID="([^"]+)"/u.exec(pointOf(id))?.[1];
			expect(pointOf(transition)).toMatch(/^[^>]*type="parTrans"/u);
		}

		const reloaded = await new PptxHandler().load(
			(await zip.generateAsync({ type: 'arraybuffer' })) as ArrayBuffer,
		);
		const element = reloaded.slides[0]?.elements.find(
			(entry): entry is SmartArtPptxElement => entry.type === 'smartArt',
		);
		expect(lines(element?.smartArtData?.drawingShapes)).toHaveLength(2);
	});
});
