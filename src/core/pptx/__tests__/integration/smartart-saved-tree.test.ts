import JSZip from 'jszip';
import { readFileSync } from 'node:fs';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { setDiagramNodeText } from '../../../diagram/edit';
import { withNativePictureLayout } from '../../../diagram/test-support/picture-layout';
import {
	smartArtSaveSource,
	resetSmartArtSave,
} from '../../core/core/runtime/smartart-save-loader';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSmartArtData } from '../../core/types/smart-art';
import {
	addSmartArtNode,
	removeSmartArtNode,
	reorderSmartArtNode,
} from '../../core/utils/smartart-editing';
import { applyBuiltinSmartArtLayout } from '../../smartart-layouts';

/**
 * What PowerPoint needs of the parts of an edited diagram. Measured over documented automation with
 * 27 gallery decks and 16 edits of each: it drops the saved drawing, and draws the diagram itself,
 * when a shape without words has a text body, when points of an earlier layout stay in the data part
 * or when a point made for a shape has none. It lays a resized diagram out from the tree of
 * presentation points it finds, not from the order of the nodes.
 */
const source = (name: string) =>
	readFileSync(new URL(`../fixtures/smartart-gallery/${name}.pptx`, import.meta.url));

type Edit = (data: PptxSmartArtData) => PptxSmartArtData;

async function open(bytes: Uint8Array | ArrayBuffer) {
	const handler = new PptxHandler();
	const { slides } = await handler.load(Uint8Array.from(new Uint8Array(bytes)).buffer);
	const element = slides[0]!.elements.find((item) => item.type === 'smartArt');
	if (element?.type !== 'smartArt' || !element.smartArtData) throw new Error('missing SmartArt');
	const read = element.smartArtData;
	const save = async (data: PptxSmartArtData) => {
		element.smartArtData = data;
		const zip = await JSZip.loadAsync(await handler.save(slides));
		const part = (name: string) => zip.file(`ppt/diagrams/${name}1.xml`)!.async('string');
		return {
			data: await part('data'),
			drawing: await part('drawing'),
			layout: await part('layout'),
		};
	};
	return { read, save };
}

const stale: Edit = (data) => ({ ...data, drawingShapes: [], drawingDirty: true });
const move: Edit = (data) => stale(reorderSmartArtNode(data, data.nodes[1]!.id, 1));
const add: Edit = (data) => stale(addSmartArtNode(data, 'Added', data.nodes[0]!.id));
const remove: Edit = (data) => stale(removeSmartArtNode(data, data.nodes[1]!.id));
const toList: Edit = (data) =>
	applyBuiltinSmartArtLayout(data, 'urn:microsoft.com/office/officeart/2005/8/layout/default');

const shapes = (drawing: string) => drawing.match(/<dsp:sp .*?<\/dsp:sp>/gsu) ?? [];
const presentations = (data: string) =>
	[...data.matchAll(/<dgm:pt modelId="([^"]+)" type="pres"><dgm:prSet ([^>]*)>/gu)].map(
		([, id, attributes]) => ({ id: id!, attributes: attributes! }),
	);
const standIns = (data: string) =>
	presentations(data).filter(({ attributes }) => attributes.includes('presName="relayout"'));

/** What a save added to the data part `before` that makes PowerPoint drop the drawing. */
function problems(
	{ data, drawing }: { data: string; drawing: string },
	before: { data: string },
): string[] {
	const found: string[] = [];
	for (const shape of shapes(drawing))
		if (/<dsp:txBody/u.test(shape) && !/<a:t>[^<]/u.test(shape)) found.push('empty text body');
	for (const { id, attributes } of presentations(data))
		if (
			attributes.includes('presStyleLbl=') &&
			![drawing, before.data].some((xml) => xml.includes(`"${id}"`))
		)
			found.push(`no shape: ${attributes}`);
	return found;
}

describe('the parts of an edited diagram, as PowerPoint reads them', () => {
	it.each([
		['hierarchy--hier5', move],
		['hierarchy--hier5', add],
		['hierarchy--hier5', toList],
		['organization-chart--hier5', remove],
		['basic-block-list--flat3', toList],
	] as [string, Edit][])('%s keeps a drawing PowerPoint uses (%#)', async (name, edit) => {
		const { read, save } = await open(source(name));
		const before = await save(read);
		expect(problems(await save(edit(read)), before)).toEqual([]);
	});

	it('lets PowerPoint make the tree anew when nodes moved or came, and only then', async () => {
		const { read, save } = await open(source('basic-block-list--flat3'));
		for (const edit of [move, add]) {
			const { data } = await save(edit(read));
			const [root, ...more] = standIns(data);
			expect(more).toEqual([]);
			expect(data).toContain(`type="presParOf" srcId="${root!.id}"`);
		}
		const renamed = await save(setDiagramNodeText(read, read.nodes[0]!.id, 'Changed'));
		expect(standIns(renamed.data)).toEqual([]);
		expect(standIns((await save(stale(read))).data)).toEqual([]);
	});

	it.each(['picture-accent-list--flat3', 'picture-grid--flat3'])(
		'%s with pictures: the same holds for the drawing the picture layout makes',
		async (name) => {
			const bytes = await withNativePictureLayout(source(name), 'ppt', name);
			for (const edit of [stale, move, add, remove]) {
				const { read, save } = await open(bytes);
				const before = await save(read);
				const saved = await save(edit(read));
				expect(problems(saved, before)).toEqual([]);
				expect(saved.data).not.toContain('presId=""');
				expect(standIns(saved.data)).toHaveLength(edit === stale ? 0 : 1);
				// The words of a node are shown once, and never in the box of its picture.
				for (const node of ['Alpha', 'Added'])
					expect(
						saved.drawing.match(new RegExp(`<a:t>${node}`, 'gu'))?.length ?? 0,
					).toBeLessThanOrEqual(1);
			}
		},
	);
});

describe('a diagram an Undo brings back after a save', () => {
	it.each([
		['move', move],
		['add', add],
		['remove', remove],
		['layout', toList],
	] as [string, Edit][])('is saved as it was before the edit: %s', async (_name, edit) => {
		const { read, save } = await open(source('hierarchy--hier5'));
		const before = await save(read);
		expect(await save(edit(structuredClone(read)))).not.toEqual(before);
		// The nodes, connections, layout and drawing of the undone edit are gone from the file.
		expect(await save(read)).toEqual(before);
	});
});

describe('the code that saves a diagram', () => {
	afterEach(() => {
		vi.restoreAllMocks();
		resetSmartArtSave();
	});

	it('is there once a deck with a diagram is open, so that a save needs no network', async () => {
		resetSmartArtSave();
		const { read, save } = await open(source('basic-block-list--flat3'));
		vi.spyOn(smartArtSaveSource, 'load').mockRejectedValue(new TypeError('Failed to fetch'));
		expect((await save(add(read))).data).toContain('Added');
	});
});
