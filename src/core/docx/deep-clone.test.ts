import { describe, expect, it } from 'vitest';
import { clonePlain } from './deep-clone';
import { deepEqual } from './deep-equal';
import { createDocument } from './model';

describe('clonePlain', () => {
	it('copies model data deeply, so changing the original leaves the copy as it was', () => {
		const model = createDocument();
		model.blocks = [
			{ type: 'paragraph', id: 'p1', runs: [{ text: 'Hello', bold: true }] },
			{ type: 'paragraph', id: 'p2', runs: [{ text: 'World', fontSize: undefined } as never] },
		];
		const copy = clonePlain(model);
		expect(copy).toEqual(model);
		expect(deepEqual(copy, model)).toBe(true);
		expect(
			Object.keys(copy.blocks[1]!.type === 'paragraph' ? copy.blocks[1]!.runs[0]! : {}),
		).toEqual(['text', 'fontSize']);
		const first = model.blocks[0]!;
		if (first.type === 'paragraph') first.runs[0]!.text = 'Changed';
		expect(copy.blocks[0]).toMatchObject({ runs: [{ text: 'Hello' }] });
	});

	it('copies dates, bytes, maps and objects without a prototype as structuredClone does', () => {
		const bare = Object.assign(Object.create(null) as Record<string, unknown>, {
			a: [1, { b: 2 }],
		});
		const value = {
			at: new Date(0),
			bytes: new Uint8Array([1, 2]),
			map: new Map([['k', { v: 1 }]]),
			bare,
		};
		const copy = clonePlain(value);
		expect(copy).toEqual(structuredClone(value));
		expect(copy.at).not.toBe(value.at);
		expect(copy.bytes).not.toBe(value.bytes);
		expect(copy.map.get('k')).not.toBe(value.map.get('k'));
		expect(Object.getPrototypeOf(copy.bare)).toBe(null);
		expect(copy.bare.a).not.toBe(bare.a);
	});
});
