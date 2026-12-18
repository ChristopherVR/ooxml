import { afterAll, beforeAll } from 'vitest';

const RECTS = ['getClientRects', 'getBoundingClientRect'] as const;

/**
 * Gives a test file the text layout jsdom lacks, which an edit, undo or paste asks for when the
 * cursor is in the editor and it scrolls there. Other files in the worker may have their own
 * layout, so that is put back.
 */
export function stubTextLayout(): void {
	const own = RECTS.map((name) => Object.getOwnPropertyDescriptor(Range.prototype, name));
	beforeAll(() => {
		Object.defineProperties(Range.prototype, {
			getClientRects: { configurable: true, writable: true, value: () => [] },
			getBoundingClientRect: { configurable: true, writable: true, value: () => new DOMRect() },
		});
	});
	afterAll(() => {
		RECTS.forEach((name, index) => {
			const before = own[index];
			if (before) Object.defineProperty(Range.prototype, name, before);
			else Reflect.deleteProperty(Range.prototype, name);
		});
	});
}
