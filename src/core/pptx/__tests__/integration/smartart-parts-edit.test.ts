/**
 * Construct-level edit evidence for SmartArt settings kept in the diagram parts.
 *
 * - Colour-list methods and hue directions (`dgm:*ClrLst/@meth`, `@hueDir`):
 *   typed per style label on `colorTransform.labels` and written back into the
 *   colours part when that list is edited.
 * - A point's `dgm:prSet/@coherent3DOff`: Reset Graphic clears it (the only
 *   edit that touches it); a text edit keeps it as authored.
 * - The layout direction (`dgm:dir`): the authored value survives a text edit,
 *   and Right to Left writes the new direction onto the data model's root
 *   presentation point (creating it in a generated deck that lacks one).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { setDiagramNodeText } from '../../../diagram/edit';
import { PptxHandler } from '../../core/PptxHandler';
import type { SmartArtPptxElement } from '../../core/types/elements';
import type { PptxSmartArtData } from '../../core/types/smart-art';
import { resetSmartArtFormatting } from '../../core/utils/smartart-reset-formatting';
import type { PptxData } from '../../index';

const fixture = fileURLToPath(
	new URL('../fixtures/e2e/smartart-build-reveal.pptx', import.meta.url),
);

const orgChart = fileURLToPath(
	new URL('../fixtures/corpus/smartart-orgchart-hierbranch.pptx', import.meta.url),
);

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

/** The fixture with span/ccw and cycle/cw colour lists, a reversed layout and coherent 3D off. */
async function deck(): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	const colors = await zip.file('ppt/diagrams/colors1.xml')!.async('string');
	zip.file(
		'ppt/diagrams/colors1.xml',
		colors
			.replace('<dgm:fillClrLst meth="cycle">', '<dgm:fillClrLst meth="span" hueDir="ccw">')
			.replace('<dgm:linClrLst meth="repeat">', '<dgm:linClrLst meth="cycle" hueDir="cw">'),
	);
	const layout = await zip.file('ppt/diagrams/layout1.xml')!.async('string');
	zip.file('ppt/diagrams/layout1.xml', layout.replace('<dgm:dir/>', '<dgm:dir val="rev"/>'));
	const data = await zip.file('ppt/diagrams/data1.xml')!.async('string');
	zip.file(
		'ppt/diagrams/data1.xml',
		data.replace(/(<dgm:prSet presAssocID="[^"]+" presName="node")/, '$1 coherent3DOff="1"'),
	);
	return buffer(await zip.generateAsync({ type: 'uint8array' }));
}

function smartArt(data: PptxData): SmartArtPptxElement {
	const element = data.slides
		.flatMap((slide) => slide.elements)
		.find((candidate): candidate is SmartArtPptxElement => candidate.type === 'smartArt');
	if (!element?.smartArtData) throw new Error('missing SmartArt');
	return element;
}

/** What the SmartArt Design > Right to Left command does to the model. */
const rightToLeft = (data: PptxSmartArtData): PptxSmartArtData => ({
	...data,
	presLayoutVars: {
		...data.presLayoutVars,
		direction: data.presLayoutVars?.direction === 'rev' ? 'norm' : 'rev',
	},
	drawingShapes: [],
	drawingDirty: true,
});

const part = async (bytes: Uint8Array, name: string) =>
	(await JSZip.loadAsync(bytes)).file(`ppt/diagrams/${name}`)!.async('string');

describe('smartArt colour-list method and hue direction edits', () => {
	it('writes edited methods and hue directions to the colours part and reloads them', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(await deck());
		const element = smartArt(data);
		const transform = element.smartArtData!.colorTransform!;
		const labels = transform.labels!;
		const index = labels.findIndex((label) => label.fill?.method === 'span');
		expect(index).toBeGreaterThanOrEqual(0);
		const edited = labels[index]!;
		expect(edited.fill).toMatchObject({ method: 'span', hueDirection: 'ccw' });
		const untouched = labels.map((label) => label.name).filter((_, i) => i !== index);
		element.smartArtData!.colorTransform = {
			...transform,
			labels: labels.map((label, i) =>
				i === index
					? {
							...label,
							fill: { method: 'repeat', hueDirection: 'cw' },
							line: { method: 'span', hueDirection: 'ccw' },
						}
					: label,
			),
		};
		element.smartArtData!.colorTransformDirty = true;
		const saved = await handler.save(data.slides);

		const colors = await part(saved, 'colors1.xml');
		const label = colors.match(
			new RegExp(`<dgm:styleLbl name="${edited.name}">[\\s\\S]*?</dgm:styleLbl>`),
		)?.[0];
		expect(label).toMatch(/<dgm:fillClrLst\b(?=[^>]*meth="repeat")(?=[^>]*hueDir="cw")/);
		expect(label).toMatch(/<dgm:linClrLst\b(?=[^>]*meth="span")(?=[^>]*hueDir="ccw")/);
		// The list's colours are kept, only its interpolation changed.
		expect(label).toMatch(/<dgm:fillClrLst\b[^>]*>\s*<a:(?:schemeClr|srgbClr)\b/);

		const reloaded = smartArt(await new PptxHandler().load(buffer(saved))).smartArtData!;
		const again = reloaded.colorTransform!.labels!.find((item) => item.name === edited.name);
		expect(again?.fill).toMatchObject({ method: 'repeat', hueDirection: 'cw' });
		expect(again?.line).toMatchObject({ method: 'span', hueDirection: 'ccw' });
		expect(
			reloaded
				.colorTransform!.labels!.map((item) => item.name)
				.filter((name) => name !== edited.name),
		).toEqual(untouched);
		expect(reloaded.nodes.map((node) => node.text)).toEqual(['Alpha', 'Beta', 'Gamma']);
	});
});

describe('smartArt coherent3DOff and layout direction edits', () => {
	it('keeps coherent3DOff and the reversed direction through a node text edit', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(await deck());
		const element = smartArt(data);
		const flagged = element.smartArtData!.nodes.find((node) => node.coherent3DOff);
		expect(flagged).toBeDefined();
		const beta = element.smartArtData!.nodes.find((node) => node.text === 'Beta')!;
		element.smartArtData = setDiagramNodeText(element.smartArtData!, beta.id, 'Beta edited');
		const saved = await handler.save(data.slides);

		expect(await part(saved, 'data1.xml')).toMatch(
			/<dgm:prSet\b(?=[^>]*presName="node")(?=[^>]*coherent3DOff="1")/,
		);
		expect(await part(saved, 'layout1.xml')).toMatch(/<dgm:dir val="rev"\s*\/?>/);
		const reloaded = smartArt(await new PptxHandler().load(buffer(saved))).smartArtData!;
		expect(reloaded.nodes.map((node) => node.text)).toEqual(['Alpha', 'Beta edited', 'Gamma']);
		expect(reloaded.nodes.find((node) => node.id === flagged!.id)?.coherent3DOff).toBe(true);
	});

	it('clears coherent3DOff on Reset Graphic and keeps the rest of the point', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(await deck());
		const element = smartArt(data);
		const flagged = element.smartArtData!.nodes.find((node) => node.coherent3DOff)!;
		element.smartArtData = resetSmartArtFormatting(element.smartArtData!, element);
		const saved = await handler.save(data.slides);

		const dataPart = await part(saved, 'data1.xml');
		expect(dataPart).not.toContain('coherent3DOff');
		expect(dataPart.match(/<dgm:prSet\b[^>]*presName="node"/g)).toHaveLength(3);
		const reloaded = smartArt(await new PptxHandler().load(buffer(saved))).smartArtData!;
		expect(reloaded.nodes.find((node) => node.id === flagged.id)?.coherent3DOff).toBeUndefined();
		expect(reloaded.nodes.map((node) => node.text)).toEqual(['Alpha', 'Beta', 'Gamma']);
	});

	it('writes a Right to Left direction change to the root presentation point and reloads it', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(await deck());
		const element = smartArt(data);
		const layoutBefore = await part(new Uint8Array(await deck()), 'layout1.xml');
		const original = element.smartArtData!.presLayoutVars?.direction;
		expect(original).not.toBe('rev');
		// What the SmartArt Design > Right to Left command does to the model.
		element.smartArtData = rightToLeft(element.smartArtData!);
		const saved = await handler.save(data.slides);

		// The layout definition is not touched; the data model's root presentation point (created,
		// since this generated deck has none) carries the direction, with its presOf connection.
		expect(await part(saved, 'layout1.xml')).toBe(layoutBefore);
		const dataPart = await part(saved, 'data1.xml');
		const root = dataPart.match(/<dgm:pt\b[^>]*type="pres"[^>]*>[\s\S]*?<\/dgm:pt>/)?.[0];
		expect(root).toMatch(/presAssocID="\{00000000-0000-4000-8000-000000000000\}"/);
		expect(root).toMatch(/presName="diagram"/);
		expect(root).toMatch(/<dgm:presLayoutVars><dgm:dir val="rev"\/><\/dgm:presLayoutVars>/);
		expect(dataPart).toMatch(
			/<dgm:cxn\b(?=[^>]*type="presOf")(?=[^>]*srcId="\{00000000-0000-4000-8000-000000000000\}")/,
		);
		const reloaded = smartArt(await new PptxHandler().load(buffer(saved)));
		expect(reloaded.smartArtData!.presLayoutVars?.direction).toBe('rev');
		expect(reloaded.smartArtData!.nodes.map((node) => node.text)).toEqual([
			'Alpha',
			'Beta',
			'Gamma',
		]);

		// Right to Left again: back to the default, a bare dgm:dir on the same point.
		const handler2 = new PptxHandler();
		const data2 = await handler2.load(buffer(saved));
		const element2 = smartArt(data2);
		element2.smartArtData = rightToLeft(element2.smartArtData!);
		const again = await handler2.save(data2.slides);
		const againPart = await part(again, 'data1.xml');
		expect(againPart).toMatch(/<dgm:presLayoutVars><dgm:dir\/><\/dgm:presLayoutVars>/);
		expect(
			againPart.match(/type="presOf" srcId="\{00000000-0000-4000-8000-000000000000\}"/g),
		).toHaveLength(1);
		const third = smartArt(await new PptxHandler().load(buffer(again))).smartArtData!;
		// A bare dgm:dir is the schema default (norm), which the reader leaves unset.
		expect(third.presLayoutVars).toBeDefined();
		expect(third.presLayoutVars?.direction).toBeUndefined();
	});

	it('writes dgm:dir into the existing root presentation point of a PowerPoint org chart', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(readFileSync(orgChart)));
		const element = smartArt(data);
		expect(element.smartArtData!.presLayoutVars?.direction).toBeUndefined();
		const before = await part(new Uint8Array(readFileSync(orgChart)), 'data1.xml');
		element.smartArtData = rightToLeft(element.smartArtData!);
		const saved = await handler.save(data.slides);

		const dataPart = await part(saved, 'data1.xml');
		expect(dataPart).toMatch(
			/presName="hierChild1" presStyleCnt="0"><dgm:presLayoutVars><dgm:orgChart val="1"\/><dgm:chPref val="1"\/><dgm:dir val="rev"\/><dgm:animOne/,
		);
		// No second root point or presOf connection is added.
		const count = (xml: string, pattern: RegExp) => xml.match(pattern)?.length ?? 0;
		expect(count(dataPart, /type="pres"/g)).toBe(count(before, /type="pres"/g));
		expect(count(dataPart, /type="presOf"/g)).toBe(count(before, /type="presOf"/g));
		const reloaded = smartArt(await new PptxHandler().load(buffer(saved))).smartArtData!;
		expect(reloaded.presLayoutVars?.direction).toBe('rev');
		expect(reloaded.presLayoutVars?.orgChart).toBe(true);
	});
});
