import { describe, expect, it } from 'vitest';

import type { PptxElement } from '../../core/types';
import { deleteSlideInk, hasDeletableInk } from './delete-ink';

const box = { x: 0, y: 0, width: 10, height: 10 };
const ink = (id: string, extra = {}) =>
	({ id, type: 'ink', ...box, inkPaths: ['M 0 0 L 5 5'], ...extra }) as PptxElement;
const shape = (id: string) => ({ id, type: 'shape', shapeType: 'rect', ...box }) as PptxElement;
const group = (id: string, children: PptxElement[], extra = {}) =>
	({ id, type: 'group', ...box, children, ...extra }) as PptxElement;
const part = (id: string, inkStrokes?: unknown[]) =>
	({ id, type: 'contentPart', ...box, inkStrokes }) as PptxElement;

describe('deleteSlideInk', () => {
	it('deletes drawings and ink parts, and keeps everything else as it was', () => {
		const kept = shape('s');
		const other = part('foreign');
		const elements = [ink('i'), kept, part('p', [{ path: 'M 0 0 L 1 1' }]), other];
		const result = deleteSlideInk(elements)!;
		expect(result).toHaveLength(2);
		expect(result[0]).toBe(kept);
		expect(result[1]).toBe(other);
		expect(elements).toHaveLength(4);
	});

	it('reaches into groups and drops the ones it empties', () => {
		const untouched = group('g3', [shape('c')]);
		const result = deleteSlideInk([
			group('g1', [ink('a'), shape('b')]),
			group('g2', [group('g2a', [ink('d')])]),
			untouched,
		])!;
		expect(result.map(({ id }) => id)).toEqual(['g1', 'g3']);
		expect((result[0] as { children: PptxElement[] }).children.map(({ id }) => id)).toEqual(['b']);
		expect(result[1]).toBe(untouched);
	});

	it('keeps locked ink, and has nothing to do when that is all', () => {
		const locks = { locks: { noSelect: true } };
		const locked = [ink('i', locks), group('g', [ink('a')], locks)];
		expect(hasDeletableInk(locked)).toBe(false);
		expect(deleteSlideInk(locked)).toBeUndefined();
		expect(deleteSlideInk([...locked, ink('free')])).toEqual(locked);
		expect(deleteSlideInk([])).toBeUndefined();
	});
});
