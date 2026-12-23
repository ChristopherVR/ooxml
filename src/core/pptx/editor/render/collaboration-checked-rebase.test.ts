import { describe, expect, it } from 'vitest';

import type { PptxSlide } from '../../index';
import { rebaseSlides, tryRebaseSlides } from './collaboration-reconcile';

function deck(text: string, x = 1, bold = false): PptxSlide[] {
	return [
		{
			id: 'slide',
			rId: 'rId1',
			slideNumber: 1,
			elements: [
				{
					id: 'title',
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
		const next = { ...slides[0]!, id: 'other' };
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
