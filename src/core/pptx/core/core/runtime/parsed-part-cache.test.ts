import { describe, expect, it } from 'vitest';

import { ParsedPartCache, copyPlainData } from './parsed-part-cache';

describe('parsed part cache', () => {
	it('builds once per text and scope and hands out independent copies', () => {
		const cache = new ParsedPartCache();
		let builds = 0;
		const build = () => {
			builds++;
			return { name: 'basic', labels: [{ name: 'node0', fill: ['#4472C4'] }] };
		};
		const first = cache.resolve('layout', '<layoutDef/>', build);
		const second = cache.resolve('layout', '<layoutDef/>', build);
		expect(builds).toBe(1);
		expect(second).toEqual(first);
		expect(second).not.toBe(first);
		first.labels[0]!.fill.push('#ED7D31');
		first.name = 'edited';
		expect(cache.resolve('layout', '<layoutDef/>', build)).toEqual({
			name: 'basic',
			labels: [{ name: 'node0', fill: ['#4472C4'] }],
		});
		cache.resolve('layout', '<layoutDef uniqueId="other"/>', build);
		cache.resolve('quickStyle\u00001', '<layoutDef/>', build);
		expect(builds).toBe(3);
	});

	it('keeps an undefined result and does not keep a failed build', () => {
		const cache = new ParsedPartCache();
		let builds = 0;
		expect(cache.resolve('colors', 'x', () => (builds++, undefined))).toBeUndefined();
		expect(cache.resolve('colors', 'x', () => (builds++, undefined))).toBeUndefined();
		expect(builds).toBe(1);
		expect(() =>
			cache.resolve('colors', 'y', () => {
				throw new Error('bad part');
			}),
		).toThrow('bad part');
		expect(cache.resolve('colors', 'y', () => 'built')).toBe('built');
	});

	it('names identities and forgets everything on clear', () => {
		const cache = new ParsedPartCache();
		const a = {};
		const b = {};
		expect(cache.identity(undefined)).toBe(0);
		expect(cache.identity(a)).toBe(cache.identity(a));
		expect(cache.identity(a)).not.toBe(cache.identity(b));
		let builds = 0;
		cache.resolve('s', 't', () => ++builds);
		cache.clear();
		cache.resolve('s', 't', () => ++builds);
		expect(builds).toBe(2);
	});

	it('copies plain data deeply and carries other objects over', () => {
		const bytes = new Uint8Array([1, 2]);
		const shared = { x: 1 };
		const source = { list: [shared, shared], bytes, nested: { deep: [1, [2]] }, none: undefined };
		const copy = copyPlainData(source);
		expect(copy).toEqual(source);
		expect(copy.nested).not.toBe(source.nested);
		expect(copy.list[0]).not.toBe(shared);
		expect(copy.list[0]).toBe(copy.list[1]);
		expect(copy.bytes).toBe(bytes);
		expect('none' in copy).toBe(true);
	});
});
