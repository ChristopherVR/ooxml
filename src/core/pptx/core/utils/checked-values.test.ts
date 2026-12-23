import { describe, expect, it } from 'vitest';

import { checkedValues, isPlainRecord } from './checked-values';

/** Leaves out every text that starts with `no`. */
const text = (_field: string, value: string) => (value.startsWith('no') ? undefined : value);

describe('checkedValues', () => {
	it('gives back the same object when every value is allowed', () => {
		const model = { a: 'yes', list: ['x', { b: 1 }], bytes: new Uint8Array(2) };
		expect(checkedValues(model, { text, keepsInstances: true })).toBe(model);
	});

	it('copies only what is around a value it leaves out', () => {
		const untouched = { b: 'yes' };
		const model = { untouched, style: { color: 'no', size: 2 }, list: ['a', 'no', 'c'] };
		const refused: string[] = [];
		const next = checkedValues(model, { text, refuse: (field) => refused.push(field) });
		expect(next).toEqual({ untouched, style: { size: 2 }, list: ['a', '', 'c'] });
		expect(next.untouched).toBe(untouched);
		expect(model.style.color).toBe('no');
		expect(refused).toEqual(['color', 'list']);
	});

	it('stays a list when the outermost value is one', () => {
		expect(checkedValues([{ a: 'no' }, { a: 'yes' }], { text })).toEqual([{}, { a: 'yes' }]);
	});

	it('leaves out bytes and class instances unless they are to be kept', () => {
		const bytes = new Uint8Array(2);
		expect(checkedValues({ bytes }, { text })).toEqual({});
		expect(checkedValues({ bytes }, { text, keepsInstances: true }).bytes).toBe(bytes);
	});

	it('reads a value that is held in many places once', () => {
		let reads = 0;
		const count = (_field: string, value: string) => {
			reads += 1;
			return value;
		};
		let shared: Record<string, unknown> = { text: 'a' };
		for (let level = 0; level < 40; level++) shared = { left: shared, right: shared };
		checkedValues(shared, { text: count });
		expect(reads).toBe(1);
	});

	it('reads a map of pictures by its values, whatever its keys are', () => {
		const asked: string[] = [];
		const note = (field: string, value: string) => {
			asked.push(field);
			return text(field, value);
		};
		const pictureUrls = { 'ppt/media/a.png': 'yes', 'a.xml': 'no', '@_b': 'no', c: { d: 'yes' } };
		// The same object under another field is read by its own names there.
		const model = { other: pictureUrls, pictureUrls };
		const refused: string[] = [];
		const next = checkedValues(model, { text: note, refuse: (field) => refused.push(field) });
		expect(next.pictureUrls).toEqual({ 'ppt/media/a.png': 'yes' });
		expect(next.other).toBe(pictureUrls);
		expect(asked).toEqual(['ppt/media/a.png', 'd', 'pictureUrl', 'pictureUrl', 'pictureUrl']);
		expect(refused).toEqual(['pictureUrl', 'pictureUrl', 'pictureUrl']);
		expect(checkedValues({ pictureUrls: ['no', 'yes'] }, { text })).toEqual({
			pictureUrls: ['', 'yes'],
		});
	});

	it('leaves out a value that holds itself', () => {
		const inner: Record<string, unknown> = { name: 'a' };
		inner.again = inner;
		expect(checkedValues({ inner }, { text })).toEqual({ inner: { name: 'a' } });
	});

	it('leaves out a number that is not allowed, and keeps its place in a list', () => {
		const number = (field: string, value: number) => field !== 'size' || value < 10;
		const refused: string[] = [];
		const refuse = (field: string) => refused.push(field);
		const model = { size: 12, count: 12, list: [Number.NaN, 1], inner: { size: [1, 12, 3] } };
		const next = checkedValues(model, { text, number, refuse });
		expect(next).toEqual({ count: 12, list: [Number.NaN, 1], inner: { size: [1, 0, 3] } });
		expect(next.list).toBe(model.list);
		expect(refused).toEqual(['size', 'size']);
		expect(checkedValues(model, { text })).toBe(model);
	});

	it('knows an object literal of any realm', () => {
		expect(isPlainRecord({})).toBe(true);
		expect(isPlainRecord(Object.create(null) as object)).toBe(true);
		expect(isPlainRecord(new Map())).toBe(false);
	});
});
