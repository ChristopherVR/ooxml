// @vitest-environment jsdom
// A picture's preview on the Print Layout pages: over the picture drawn there, and gone again.
import { describe, expect, it } from 'vitest';
import {
	imageRel,
	noisePng,
	openPackage,
	packageOf,
	paragraph,
	pictureRun,
	setUpEditors,
} from './__fixtures__/picture-stories';
import { pictureAttrs, pictureOf } from './picture-format-commands';
import { paintOnPages } from './print-picture-preview';

setUpEditors();

async function onPages() {
	const { view, picturePositions } = await openPackage(
		await packageOf({
			body: paragraph(pictureRun({ id: 1 })),
			bodyRels: imageRel('rId1', 'media/image1.png'),
			parts: { 'word/media/image1.png': noisePng(240, 120) },
		}),
	);
	const pos = picturePositions()[0]!;
	const node = view.state.doc.nodeAt(pos)!;
	const $pos = view.state.doc.resolve(pos);
	const element = document.createElement('div');
	const line = document.createElement('div');
	line.className = 'dve-print-line';
	line.dataset.blockId = String($pos.parent.attrs.id);
	const drawn = document.createElement('img');
	drawn.className = 'dve-print-picture';
	drawn.dataset.sourceStart = String($pos.parentOffset);
	Object.assign(drawn.style, { left: '12px', top: '3px', width: '240px', height: '120px' });
	const other = drawn.cloneNode() as HTMLElement;
	other.dataset.sourceStart = '99';
	line.append(drawn, other);
	element.append(line);
	document.body.append(element);
	const show = (partName: string) => {
		const undo: (() => void)[] = [];
		paintOnPages(
			{ view, pos },
			{
				node: node.type.create(pictureAttrs(node, { ...pictureOf(node), partName })),
				source: (part) => (part === 'preview' ? 'blob:preview' : undefined),
			},
			{ element, pictureUrl: () => 'blob:document', theme: undefined },
			undo,
		);
		return () => undo.forEach((step) => step());
	};
	return { line, drawn, other, show, view, pos, node };
}

describe('a picture preview on the pages', () => {
	it('stands in the place of the picture until it is taken away', async () => {
		const { line, drawn, other, show } = await onPages();
		const undo = show('preview');
		const shown = line.querySelector<HTMLElement>('.dve-print-picture-preview')!;
		expect(shown.getAttribute('src')).toBe('blob:preview');
		expect(shown.style).toMatchObject({ left: '12px', top: '3px', width: '240px' });
		// Not a picture of the document, for a press or a command that looks for one.
		expect(shown.dataset.sourceStart).toBeUndefined();
		expect(drawn.style.visibility).toBe('hidden');
		expect(other.style.visibility).toBe('');
		undo();
		expect(line.children).toHaveLength(2);
		expect(drawn.style.visibility).toBe('');
	});

	it('uses the images of the document for a look that needs no drawing', async () => {
		const { line, show } = await onPages();
		show('word/media/image1.png');
		expect(line.querySelector('.dve-print-picture-preview')!.getAttribute('src')).toBe(
			'blob:document',
		);
	});

	it('shows nothing where the pages do not have the picture', async () => {
		const { view, pos, node } = await onPages();
		const preview = { node, source: () => undefined };
		const element = document.createElement('div');
		const pages = { element, pictureUrl: () => undefined, theme: undefined };
		const undo: (() => void)[] = [];
		paintOnPages({ view, pos }, preview, pages, undo);
		paintOnPages({ view, pos }, preview, undefined, undo);
		expect(undo).toEqual([]);
	});
});
