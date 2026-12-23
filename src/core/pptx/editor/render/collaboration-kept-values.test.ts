import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import type { PptxSlide } from '../../index';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import type { YDocLike, YjsFactories } from './collaboration-sync';
import { readSlidesFromYDoc, writeSlidesToYDoc } from './collaboration-sync';

type Fields = Record<string | number, unknown>;
type Run = { insert: string; attributes: { s: string } };

/** What stands at `path` in `value`, to read or to edit. */
const at = (value: unknown, ...path: (string | number)[]): Fields =>
	path.reduce((found, key) => found[key] as Fields, value as Fields);
const listAt = (value: unknown, ...path: (string | number)[]): Fields[] =>
	at(value, ...path) as unknown as Fields[];

const factories: YjsFactories = {
	createMap: () => new Y.Map() as unknown as ReturnType<YjsFactories['createMap']>,
	createArray: () => new Y.Array() as unknown as ReturnType<YjsFactories['createArray']>,
	createText: () => new Y.Text() as unknown as ReturnType<YjsFactories['createText']>,
};

/** A colour of a later version, which this one does not paint. */
const LATER = 'color(from red srgb r g b / 0.5) ? later';
const box = { x: 0, y: 0, width: 10, height: 10 };
const cell = (text: string, style: Fields = {}): Fields => ({ text, style });
const table = (): Fields => ({
	...box,
	id: 't',
	type: 'table',
	tableData: {
		columnWidths: [0.5, 0.5],
		rows: [
			{ height: 10, cells: [cell('a', { backgroundColor: LATER, bold: true }), cell('b')] },
			{ height: 10, cells: [cell('c'), cell('d')] },
		],
	},
});
const shape = (id: string, fields: Fields = {}): Fields => ({
	...box,
	id,
	type: 'shape',
	...fields,
});
const slideOf = (id: string, ...elements: Fields[]): PptxSlide =>
	({ id, rId: id, slideNumber: 1, elements }) as unknown as PptxSlide;

/** A room with `slides`, and the deck that this page shows of it. */
function room(...slides: PptxSlide[]) {
	const doc = new Y.Doc();
	const ydoc = doc as unknown as YDocLike;
	writeSlidesToYDoc(slides, ydoc, factories);
	return {
		doc,
		/** Write the deck of this page after `edit`, as an editor does that copies what it changes. */
		write(edit: (slides: Fields[]) => unknown = () => {}): void {
			const shown = structuredClone(readSlidesFromYDoc(ydoc)) as unknown as Fields[];
			edit(shown);
			reconcileSlidesInYDoc(shown as unknown as PptxSlide[], ydoc, factories);
		},
		/** What the room holds of element `id`. */
		held(id: string): Fields {
			for (const slide of doc.getArray<Y.Map<unknown>>('pptx:slides')) {
				for (const map of slide.get('elements') as Y.Array<Y.Map<unknown>>) {
					if (map.get('id') === id) return map.toJSON();
				}
			}
			throw new Error(`no element ${id}`);
		},
		/** The runs of the first shape as the room holds them. */
		runs(): Run[] {
			const slide = doc.getArray<Y.Map<unknown>>('pptx:slides').get(0);
			const first = (slide.get('elements') as Y.Array<Y.Map<unknown>>).get(0);
			return (first.get('textBody') as Y.Text).toDelta() as Run[];
		},
		ids: (): unknown[] =>
			(
				doc.getArray<Y.Map<unknown>>('pptx:slides').get(0).get('elements') as Y.Array<
					Y.Map<unknown>
				>
			).map((map) => map.get('id')),
	};
}

const cellsOf = (held: Fields): Fields[] =>
	listAt(JSON.parse(held._td as string), 'rows').flatMap((row) => listAt(row, 'cells'));

describe('values this page did not show', () => {
	it('are not shown, and writing the deck back changes nothing in the room', () => {
		const { doc, write, held } = room(slideOf('s', table()));
		const before = held('t');
		let updates = 0;
		doc.on('update', () => (updates += 1));
		write(([slide]) => {
			expect(at(slide, 'elements', 0, 'tableData', 'rows', 0, 'cells', 0).style).toEqual({
				bold: true,
			});
		});
		expect(held('t')).toEqual(before);
		expect(updates).toBe(0);
	});

	it('stay when something else on the slide is edited', () => {
		const { write, held } = room(slideOf('s', table(), shape('o', { name: 'Logo' })));
		const before = held('t');
		write(([slide]) => (at(slide, 'elements', 1).x = 50));
		expect(held('o').x).toBe(50);
		expect(held('t')).toEqual(before);
	});

	it('go when the value that held them is edited, which is then what this page has', () => {
		const { write, held } = room(slideOf('s', table()));
		write(([slide]) => {
			at(slide, 'elements', 0, 'tableData', 'rows', 1, 'cells', 1).text = 'typed';
		});
		const cells = cellsOf(held('t'));
		expect(cells.map(({ text }) => text)).toEqual(['a', 'b', 'c', 'typed']);
		expect(cells[0]!.style).toEqual({ bold: true });
	});

	it('never come back over a fill that is set or cleared here', () => {
		const shapeStyle = { fillMode: 'gradient', fillGradient: LATER, strokeWidth: 2 };
		for (const next of [{ fillMode: 'solid', fillColor: '#112233' }, { fillMode: 'none' }, {}]) {
			const { write, held } = room(slideOf('s', shape('o', { shapeStyle })));
			write(([slide]) => (at(slide, 'elements', 0).shapeStyle = next));
			expect(JSON.parse(held('o')._ss as string)).toEqual(next);
		}
	});

	it('stay in a text while another shape is edited', () => {
		const textSegments = [
			{ text: 'One ', style: { color: LATER, bold: true } },
			{ text: 'two', style: { bold: true } },
		];
		const { write, runs } = room(slideOf('s', shape('o', { textSegments }), shape('p')));
		const before = runs();
		// Without the colour, the two runs look the same.
		write(([slide]) => (at(slide, 'elements', 1).x = 5));
		expect(runs()).toEqual(before);
		write(([slide]) => (listAt(slide, 'elements', 0, 'textSegments')[1]!.text = 'three'));
		expect(runs().map(({ insert }) => insert)).toEqual(['One three']);
	});

	it('stay in the shapes of a group while another shape is edited', () => {
		const children = [shape('c1', { shapeStyle: { fillColor: LATER } }), shape('c2')];
		const group = { ...box, id: 'g', type: 'group', children };
		const { write, held } = room(slideOf('s', group, shape('p')));
		write(([slide]) => (at(slide, 'elements', 1).x = 5));
		expect((JSON.parse(held('g')._ch as string) as Fields[])[0]!.shapeStyle).toEqual({
			fillColor: LATER,
		});
		write(([slide]) => (at(slide, 'elements', 0, 'children', 1).name = 'Second'));
		const written = JSON.parse(held('g')._ch as string) as Fields[];
		expect(written[0]!.shapeStyle).toEqual({});
		expect(written[1]!.name).toBe('Second');
	});

	it('stay when they are a shared type of a later version', () => {
		const { doc, write, held } = room(slideOf('s', shape('o')));
		const slide = doc.getArray<Y.Map<unknown>>('pptx:slides').get(0);
		(slide.get('elements') as Y.Array<Y.Map<unknown>>).get(0).set('altText', new Y.Text('later'));
		write(([own]) => (at(own, 'elements', 0).x = 5));
		expect(held('o')).toMatchObject({ x: 5, altText: 'later' });
	});

	it('go with the next write when they name an address', () => {
		const paints = [
			'linear-gradient(red, blue), url(a.png)',
			'image-set("a.png" 1x)',
			'linear-gradient(red, blue), "//pictures.test/a.png"',
			'red\\3b',
		];
		for (const fillGradient of paints) {
			const shapeStyle = { fillGradient, strokeWidth: 2 };
			const { write, held } = room(slideOf('s', shape('o', { shapeStyle }), shape('p')));
			write(([slide]) => (at(slide, 'elements', 1).x = 5));
			expect(JSON.parse(held('o')._ss as string), fillGradient).toEqual({ strokeWidth: 2 });
		}
	});

	it('go with the element or the field that is deleted', () => {
		const fields = { shapeStyle: { fillColor: LATER, strokeWidth: 2 } };
		const { write, held, ids } = room(slideOf('s', table(), shape('o', fields)));
		write(([slide]) => {
			listAt(slide, 'elements').shift();
			delete at(slide, 'elements', 0).shapeStyle;
		});
		expect(ids()).toEqual(['o']);
		expect(Object.values(held('o')).join()).not.toContain('later');
	});
});

describe('a deck of which everything is shown', () => {
	it('is written as this page has it', () => {
		const { write, held } = room(
			slideOf('s', shape('o', { shapeStyle: { fillColor: '#ff0000' } })),
		);
		write(([slide]) => (at(slide, 'elements', 0).shapeStyle = { strokeColor: '#00ff00' }));
		expect(Object.values(held('o'))).toContain('{"strokeColor":"#00ff00"}');
	});
});
