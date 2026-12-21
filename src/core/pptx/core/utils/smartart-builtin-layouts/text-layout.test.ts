import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import type { SmartArtPptxElement } from '../../types';
import { listBuiltinSmartArtLayouts } from './index';
import { MAX_TEXT_SMARTART_NODES, textSmartArtData, textSmartArtNodes } from './text-layout';

const layoutId = (title: string) => {
	const entry = listBuiltinSmartArtLayouts().find((item) => item.title === title);
	if (!entry) throw new Error(`no layout ${title}`);
	return entry.id;
};
const lines = (...rows: Array<[string, number]>) => rows.map(([text, level]) => ({ text, level }));
/** Each node's text with its parent's text. */
const tree = (nodes: ReadonlyArray<{ id: string; text: string; parentId?: string | undefined }>) =>
	nodes.map((node) => [node.text, nodes.find(({ id }) => id === node.parentId)?.text ?? null]);

describe('Convert to SmartArt', () => {
	it('nests indented paragraphs and skips blank ones', () => {
		const nodes = textSmartArtNodes(
			lines(['Plan', 0], ['Scope', 1], ['  ', 1], ['Cost', 1], ['Labour', 2], ['Build', 0]),
			'x',
		);
		expect(tree(nodes)).toEqual([
			['Plan', null],
			['Scope', 'Plan'],
			['Cost', 'Plan'],
			['Labour', 'Cost'],
			['Build', null],
		]);
		expect(new Set(nodes.map(({ id }) => id)).size).toBe(5);
	});

	it('starts an indented list at the top level and nests a skipped level one step', () => {
		expect(tree(textSmartArtNodes(lines(['A', 2], ['B', 5], ['C', 3], ['D', 0]), 'x'))).toEqual([
			['A', null],
			['B', 'A'],
			['C', 'A'],
			['D', null],
		]);
	});

	it('refuses blank text, too many paragraphs and unknown layouts', () => {
		const id = layoutId('Basic Block List');
		expect(textSmartArtData(lines([' ', 0]), id, 'x')).toBeUndefined();
		const many = Array.from({ length: MAX_TEXT_SMARTART_NODES + 1 }, () => ({
			text: 'a',
			level: 0,
		}));
		expect(textSmartArtData(many, id, 'x')).toBeUndefined();
		expect(textSmartArtData(lines(['A', 0]), 'urn:nope', 'x')).toBeUndefined();
	});

	it('saves the layout and node tree and reads both back', async () => {
		const { handler, createSlide } = await PptxHandler.create({ title: 'Convert' });
		const slide = createSlide('Blank').build();
		const smartArtData = textSmartArtData(
			lines(['Plan', 0], ['Scope & cost', 1], ['Build', 0]),
			layoutId('Vertical Bullet List'),
			'sa',
		)!;
		slide.elements.push({
			type: 'smartArt',
			id: 'sa',
			name: 'SmartArt',
			x: 40,
			y: 40,
			width: 500,
			height: 300,
			smartArtData,
		} as SmartArtPptxElement);
		const bytes = await handler.save([slide]);
		const zip = await JSZip.loadAsync(bytes);
		const layout = Object.keys(zip.files).find((name) => /diagrams\/layout\d+\.xml$/u.test(name));
		expect(await zip.file(layout!)!.async('string')).toContain(layoutId('Vertical Bullet List'));
		const loaded = await new PptxHandler().load(bytes.slice().buffer as ArrayBuffer);
		const reopened = loaded.slides[0]!.elements.find(
			(element): element is SmartArtPptxElement => element.type === 'smartArt',
		)!;
		expect(tree(reopened.smartArtData!.nodes)).toEqual([
			['Plan', null],
			['Scope & cost', 'Plan'],
			['Build', null],
		]);
	});
});
