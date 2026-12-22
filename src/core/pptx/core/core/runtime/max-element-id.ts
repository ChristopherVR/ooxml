import { isFiniteNumber } from '../../../../units/finite';
import type { PptxSlide } from '../../types';

/**
 * Walk the raw XML of every slide to find the highest numeric `@_id`
 * attribute on `p:cNvPr` / `p:cNvCxnSpPr` / `p:cNvPicPr` nodes.
 * This is used to seed the element builder's ID counter so that
 * new elements never collide with existing ones.
 *
 * Implementation note (Load H1): uses an explicit-stack iterative walk
 * instead of recursion to bound stack usage on attacker-supplied XML
 * with deeply nested nodes. Also caps total visited nodes at
 * MAX_NODES to bound CPU on pathological trees.
 */
export function maxElementId(slides: PptxSlide[]): number {
	const MAX_NODES = 1_000_000;
	let max = 0;
	const stack: unknown[] = [];
	for (const slide of slides) {
		stack.push(slide.rawXml);
	}
	let visited = 0;
	while (stack.length > 0) {
		if (visited++ > MAX_NODES) {
			break;
		}
		const node = stack.pop();
		if (node === null || node === undefined || typeof node !== 'object') {
			continue;
		}
		if (Array.isArray(node)) {
			for (const item of node) {
				if (item !== null && item !== undefined && typeof item === 'object') {
					stack.push(item);
				}
			}
			continue;
		}
		const obj = node as Record<string, unknown>;
		if ('@_id' in obj) {
			const id = parseInt(String(obj['@_id']), 10);
			if (isFiniteNumber(id) && id > max) {
				max = id;
			}
		}
		for (const key in obj) {
			const value = obj[key];
			if (value !== null && typeof value === 'object') {
				stack.push(value);
			}
		}
	}
	return max;
}
