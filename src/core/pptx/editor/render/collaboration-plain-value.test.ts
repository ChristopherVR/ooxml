import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import { isPlainValue } from './collaboration-plain-value';
import { dropInvalidNested } from './collaboration-remote-nested';

/** A list that holds the same list twice, `levels` deep: 2 ** levels ways lead to the last one. */
function shared(levels: number): unknown[] {
	let list: unknown[] = ['end'];
	for (let level = 0; level < levels; level++) list = [list, list];
	return list;
}

describe('isPlainValue', () => {
	it('accepts what JSON can say, and a value left undefined', () => {
		for (const value of [
			undefined,
			null,
			'',
			0,
			true,
			[],
			{ a: [1, { b: null, c: undefined }] },
			Object.assign(Object.create(null) as object, { a: 1 }),
			[1, 'a', [false]],
		]) {
			expect(isPlainValue(value)).toBe(true);
		}
	});

	it('refuses shared types, bytes, instances and functions, also inside a plain value', () => {
		const doc = new Y.Doc();
		for (const value of [
			doc,
			doc.getMap('m'),
			doc.getArray('a'),
			doc.getText('t'),
			new Uint8Array(4),
			new Map(),
			new Date(0),
			() => 1,
			Symbol('s'),
			1n,
			Object.create({ inherited: 1 }),
		]) {
			expect(isPlainValue(value)).toBe(false);
			expect(isPlainValue({ list: [value] })).toBe(false);
		}
	});

	it('refuses a value that is inside itself, and one deeper than any model', () => {
		const loop: Record<string, unknown> = {};
		loop.self = [loop];
		expect(isPlainValue(loop)).toBe(false);
		let deep: unknown = 'end';
		for (let level = 0; level < 1_000; level++) deep = [deep];
		expect(isPlainValue(deep)).toBe(false);
	});

	it('reads an object that is used many times once', () => {
		expect(isPlainValue(shared(60))).toBe(true);
	});
});

describe('dropInvalidNested on a value that is not a tree', () => {
	const check = (value: unknown): { left: unknown; refused: string[] } => {
		const record = { value };
		const refused: string[] = [];
		dropInvalidNested(record, new Set(), (field) => refused.push(field));
		return { left: record.value, refused };
	};

	it('reads an object that is used many times once', () => {
		const value = shared(60);
		const { left, refused } = check(value);
		expect(left).toBe(value);
		expect(refused).toEqual([]);
	});

	it('leaves out a loop and what is not plain data, and keeps what is beside it', () => {
		const loop: Record<string, unknown> = { name: 'a' };
		loop.self = loop;
		expect(check(loop)).toEqual({ left: { name: 'a' }, refused: ['self'] });
		expect(check({ name: 'a', bytes: new Uint8Array(2) })).toEqual({
			left: { name: 'a' },
			refused: ['bytes'],
		});
	});

	it('keeps the workbook of a chart, which is written one byte to a key', () => {
		const chart = { externalData: { relId: 'rId1', embeddedWorkbookData: { 0: 80, 1: 75 } } };
		expect(check(chart)).toEqual({ left: chart, refused: [] });
	});
});
