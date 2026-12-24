import JSZip from 'jszip';
import { PptxHandler, PresentationBuilder } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import type { PptxSlide } from '../../index';
import { rebaseSlides, tryRebaseSlides } from './collaboration-reconcile';

function deck(text: string, x = 1, bold = false): PptxSlide[] {
	return [
		{
			id: 'slide',
			slideId: '256',
			rId: 'rId1',
			slideNumber: 1,
			elements: [
				{
					id: 'title',
					shapeId: '2',
					type: 'text',
					x,
					y: 0,
					width: 100,
					height: 30,
					text,
					textSegments: [{ text, style: { bold } }],
				},
			],
		},
	];
}

describe('tryRebaseSlides', () => {
	it('never moves B for an edit to A after reordering and reopening a package', async () => {
		const { handler, createSlide } = await PresentationBuilder.create();
		const editor = new PptxHandler();
		const reader = new PptxHandler();
		try {
			const box = { x: 10, y: 10, width: 100, height: 30 };
			const slide = createSlide('Blank').addText('A', box).addText('B', box).build();
			const bytes = await handler.save([slide]);
			const { slides: base } = await editor.load(Uint8Array.from(bytes).buffer);
			const original = base[0]!;
			const room = structuredClone(base);
			room[0]!.elements[0]!.x += 50;
			const zip = await JSZip.loadAsync(bytes);
			const xml = await zip.file(original.id)!.async('string');
			const shapes = xml.match(/<p:sp>.*?<\/p:sp>/gs)!;
			expect(shapes).toHaveLength(2);
			zip.file(
				original.id,
				xml.replace(/<p:sp>.*?<\/p:sp>/gs, () => shapes.pop()!),
			);
			const { slides: local } = await reader.load(await zip.generateAsync({ type: 'arraybuffer' }));
			const reordered = local[0]!.elements;
			expect(reordered.map((e) => e.id)).toEqual(original.elements.map((e) => e.id));
			expect(reordered.map((e) => e.shapeId)).toEqual(
				original.elements.map((e) => e.shapeId).reverse(),
			);
			expect(reordered.map((e) => 'text' in e && e.text)).toEqual(['B', 'A']);
			expect(tryRebaseSlides(base, local, room)).toEqual({ status: 'unsupported' });
			expect(tryRebaseSlides(base, room, local)).toEqual({ status: 'unsupported' });
			const reopened = await reader.load(Uint8Array.from(bytes).buffer);
			expect(tryRebaseSlides(base, reopened.slides, room)).toEqual({
				status: 'merged',
				slides: room,
			});
		} finally {
			reader.dispose();
			editor.dispose();
			handler.dispose();
		}
	});

	it('rejects a different native slide or shape behind the same editor ID', () => {
		const base = deck('A');
		const slide = deck('A');
		slide[0]!.slideId = '257';
		const shape = deck('A');
		shape[0]!.elements[0]!.shapeId = '3';
		for (const changed of [slide, shape]) {
			expect(tryRebaseSlides(base, changed, base)).toEqual({ status: 'unsupported' });
			expect(tryRebaseSlides(base, base, changed)).toEqual({ status: 'unsupported' });
		}
	});

	it('requires valid native IDs even when all snapshots agree', () => {
		for (const slideId of [undefined, '', '255', '2147483648', 'invalid']) {
			const slides = deck('A');
			slides[0]!.slideId = slideId;
			expect(tryRebaseSlides(slides, slides, slides)).toEqual({ status: 'unsupported' });
		}
		for (const shapeId of [undefined, '', '-1', '4294967296', 'invalid']) {
			const slides = deck('A');
			slides[0]!.elements[0]!.shapeId = shapeId;
			expect(tryRebaseSlides(slides, slides, slides)).toEqual({ status: 'unsupported' });
		}
	});

	it('requires unique native slide IDs and scopes native shape IDs to each slide', () => {
		const slides = deck('A');
		const next = { ...deck('B')[0]!, id: 'other', slideId: '257' };
		slides.push(next);
		expect(tryRebaseSlides(slides, slides, slides)).toEqual({ status: 'merged', slides });
		next.slideId = '0256';
		expect(tryRebaseSlides(slides, slides, slides)).toEqual({ status: 'unsupported' });
		next.slideId = '257';
		next.elements.push({ ...next.elements[0]!, id: 'body', shapeId: '02' });
		expect(tryRebaseSlides(slides, slides, slides)).toEqual({ status: 'unsupported' });
	});

	it('keeps independent words and a concurrent move without mutating the room', () => {
		const room = deck('Sales grew rapidly.', 2);
		expect(tryRebaseSlides(deck('Sales grew.'), deck('Net sales grew.'), room)).toEqual({
			status: 'merged',
			slides: deck('Net sales grew rapidly.', 2),
		});
		expect(room).toEqual(deck('Sales grew rapidly.', 2));
	});

	it('accepts identical changes and no-ops', () => {
		const room = deck('Now', 2);
		for (const local of [deck('Now', 2), deck('Then')]) {
			expect(tryRebaseSlides(deck('Then'), local, room)).toEqual({
				status: 'merged',
				slides: room,
			});
		}
	});

	it('reports the field instead of silently overwriting a move', () => {
		const base = deck('A'),
			local = deck('A', 2),
			room = deck('A', 3);
		expect(tryRebaseSlides(base, local, room)).toEqual({
			status: 'conflict',
			slideId: 'slide',
			elementId: 'title',
			field: 'x',
		});
		expect(rebaseSlides(base, local, room)).toEqual(local);
	});

	it.each([
		['Budget: $10M', 'Budget: $12M', 'Budget: $15M'],
		['Sales', 'Net Sales', 'Gross Sales'],
		['Old title', '', 'New title'],
	])('refuses competing edits to %s', (base, local, room) => {
		expect(tryRebaseSlides(deck(base), deck(local), deck(room))).toEqual({
			status: 'conflict',
			slideId: 'slide',
			elementId: 'title',
			field: 'textSegments',
		});
	});

	it('reports a slide field and withholds an otherwise clean shape edit', () => {
		const base = deck('A');
		const local = deck('B');
		const room = deck('A');
		local[0]!.name = 'Local';
		room[0]!.name = 'Room';
		expect(tryRebaseSlides(base, local, room)).toEqual({
			status: 'conflict',
			slideId: 'slide',
			field: 'name',
		});
	});

	it('rejects duplicate shape IDs and a reordered deck', () => {
		const slides = deck('A');
		const next = { ...slides[0]!, id: 'other', slideId: '257' };
		expect(tryRebaseSlides([...slides, next], [next, ...slides], [...slides, next])).toEqual({
			status: 'unsupported',
		});
		slides[0]!.elements.push({ ...slides[0]!.elements[0]! });
		expect(tryRebaseSlides(slides, slides, slides)).toEqual({ status: 'unsupported' });
	});

	it('does not treat incompatible formatting, missing targets or ambiguous IDs as success', () => {
		const base = deck('Sales grew.'),
			local = deck('Net sales grew.');
		const duplicate = [...base, ...base];
		for (const room of [deck('Sales grew rapidly.', 1, true), [], duplicate]) {
			expect(tryRebaseSlides(base, local, room).status).not.toBe('merged');
		}
		expect(tryRebaseSlides(duplicate, duplicate, duplicate)).toEqual({ status: 'unsupported' });
	});
});
