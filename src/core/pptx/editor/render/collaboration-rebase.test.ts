import { describe, expect, it } from 'vitest';

import type { PptxSlide } from '../../index';
import { adoptRoomSlides, rebaseSlides } from './collaboration-rebase';

const shape = (id: string, extra: Record<string, unknown> = {}) => ({
	id,
	type: 'text',
	x: 0,
	y: 0,
	...extra,
});
const typed = (text: string, style: Record<string, unknown> = {}) => ({
	text,
	textSegments: [{ text, style }],
});
const slide = (id: string, elements: unknown[] = [], extra: Record<string, unknown> = {}) =>
	({ id, elements, ...extra }) as unknown as PptxSlide;
const ids = (items: readonly { id: string }[]) => items.map((item) => item.id).join('');

describe('rebaseSlides', () => {
	it('returns the room itself when nothing changed locally', () => {
		const room = [slide('a', [], { notes: 'theirs' })];
		expect(rebaseSlides([slide('a')], [slide('a')], room)).toBe(room);
	});

	it('merges fields, and keeps the local value of one both changed', () => {
		const base = [slide('a', [shape('s', { shapeStyle: { fill: 'red', line: 'red' } })])];
		const local = [
			slide('a', [shape('s', { x: 5, shapeStyle: { fill: 'blue', line: 'red' } })], {
				notes: 'me',
			}),
		];
		const room = [
			slide('a', [shape('s', { x: 9, y: 9, shapeStyle: { fill: 'red', line: 'green' } })], {
				layoutPath: 'layout2',
				comments: [{ id: 'c', text: 'theirs' }],
			}),
		];
		expect(rebaseSlides(base, local, room)).toStrictEqual([
			slide('a', [shape('s', { x: 5, y: 9, shapeStyle: { fill: 'blue', line: 'green' } })], {
				layoutPath: 'layout2',
				comments: [{ id: 'c', text: 'theirs' }],
				notes: 'me',
			}),
		]);
	});

	it('keeps comments that two people added to one slide', () => {
		const base = [slide('a', [], { comments: [{ id: '1' }] })];
		const local = [slide('a', [], { comments: [{ id: '1' }, { id: 'mine' }] })];
		const room = [slide('a', [], { comments: [{ id: '1' }, { id: 'theirs' }] })];
		const [merged] = rebaseSlides(base, local, room);
		expect(merged!.comments!.map((item) => item.id).sort()).toStrictEqual(['1', 'mine', 'theirs']);
	});

	it('does not bring back what the room deleted, nor drop what it added', () => {
		const base = [slide('a', [shape('1'), shape('2')]), slide('b')];
		const local = [slide('a', [shape('1', { x: 3 }), shape('2')]), slide('b', [], { notes: 'x' })];
		const room = [slide('a', [shape('2'), shape('3')]), slide('c')];
		const merged = rebaseSlides(base, local, room);
		expect(ids(merged)).toBe('ac');
		expect(ids(merged[0]!.elements)).toBe('23');
	});

	it.each([
		// base, local, room, merged
		['abc', 'bca', 'abcx', 'bcax'],
		['abc', 'abc', 'cab', 'cab'],
		['abc', 'ac', 'acb', 'ac'],
		['abc', 'abnc', 'xabc', 'xabnc'],
		['abc', 'nabc', 'cab', 'ncab'],
		['abcd', 'dabc', 'abd', 'dab'],
		['ab', 'abmn', 'a', 'amn'],
	])('orders %s changed to %s here and %s in the room as %s', (base, local, room, expected) => {
		const deck = (order: string) => [...order].map((id) => slide(id));
		expect(ids(rebaseSlides(deck(base), deck(local), deck(room)))).toBe(expected);
	});

	it.each([
		['Hello world', 'Hello big world', 'Oh, Hello world', 'Oh, Hello big world'],
		['Hello world', 'Hello', 'Hello world!', 'Hello!'],
		['', 'mine', 'theirs', 'theirsmine'],
		['ab', 'aXb', 'aYb', 'aYXb'],
		// Typing that already reached the room, with a collaborator's beside it.
		['Hello world', 'Hello big world', 'Oh, Hello big world', 'Oh, Hello big world'],
		['Hello world', 'Hello big world', 'Hello big, big world', 'Hello big, big world'],
		['a\u{1F600}b', 'a\u{1F601}b', 'a\u{1F600}bc', 'a\u{1F601}bc'],
	])('merges typing: %s as %s and %s', (base, local, room, expected) => {
		const deck = (text: string) => [slide('a', [shape('s', typed(text))])];
		const element = rebaseSlides(deck(base), deck(local), deck(room))[0]!.elements[0];
		expect(element).toMatchObject(typed(expected));
	});

	it('keeps formatting by one person and typing by another, and paragraph breaks', () => {
		const breakRun = { text: '\n', style: {}, isParagraphBreak: true };
		const deck = (...runs: unknown[]) => [slide('a', [shape('s', { textSegments: runs })])];
		const merged = rebaseSlides(
			deck({ text: 'one', style: {} }, breakRun, { text: 'two', style: {} }),
			deck({ text: 'one', style: { bold: true } }, breakRun, { text: 'two', style: {} }),
			deck({ text: 'one', style: {} }, breakRun, breakRun, { text: 'two!', style: {} }),
		);
		expect(merged[0]!.elements[0]).toMatchObject({
			textSegments: [
				{ text: 'one', style: { bold: true } },
				breakRun,
				breakRun,
				{ text: 'two!', style: {} },
			],
		});
	});
});

describe('adoptRoomSlides', () => {
	it('takes the room alone before anything was shared, and the local edits after', () => {
		const shared = [slide('a')];
		const local = [slide('a', [], { notes: 'mine' })];
		const room = [slide('a', [], { hidden: true })];
		expect(adoptRoomSlides('', local, room)).toBe(room);
		expect(adoptRoomSlides(JSON.stringify(local), local, room)).toBe(room);
		expect(adoptRoomSlides(JSON.stringify(shared), local, room)).toStrictEqual([
			slide('a', [], { hidden: true, notes: 'mine' }),
		]);
	});
});
