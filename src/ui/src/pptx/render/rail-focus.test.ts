// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	createRailFollow,
	focusCurrentRow,
	isSlideRailInsertKey,
	railHasFocus,
} from './rail-focus';

afterEach(() => document.body.replaceChildren());

/** A rail list of `count` rows, the second current, and a button outside it. */
function rail(count = 3) {
	const list = document.createElement('div');
	list.dataset.pptxChrome = 'slide-list';
	const rows = Array.from({ length: count }, (_, index) => {
		const row = document.createElement('button');
		row.dataset.pptxChrome = 'slide-row';
		if (index === 1) row.setAttribute('aria-current', 'true');
		list.append(row);
		return row;
	});
	const outside = document.createElement('button');
	document.body.append(list, outside);
	railHasFocus(list);
	return { list, rows, outside };
}

describe('rail focus', () => {
	it('still holds focus after a render removes the focused row, until focus moves on', () => {
		const { list, rows, outside } = rail();
		rows[2]!.focus();
		rows[2]!.remove();
		expect(document.activeElement).toBe(document.body);
		expect(railHasFocus(list)).toBe(true);
		focusCurrentRow(list);
		expect(document.activeElement).toBe(rows[1]);
		outside.focus();
		expect(railHasFocus(list)).toBe(false);
	});

	it('lets a press outside the rail take focus away from it', () => {
		const { list, rows } = rail();
		rows[0]!.focus();
		rows[0]!.remove();
		document.body.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true, composed: true }));
		expect(railHasFocus(list)).toBe(false);
	});

	it('tracks a document again after the page removed its listeners', () => {
		const frame = document.createElement('iframe');
		document.body.append(frame);
		const doc = frame.contentDocument!;
		const list = doc.createElement('div');
		list.dataset.pptxChrome = 'slide-list';
		const row = doc.createElement('button');
		list.append(row);
		doc.body.append(list);
		const added = vi.spyOn(doc, 'addEventListener');
		railHasFocus(list);
		for (const [type, listener, options] of added.mock.calls) {
			doc.removeEventListener(type, listener, options);
		}
		added.mockRestore();

		railHasFocus(list);
		row.focus();
		row.remove();
		expect(railHasFocus(list)).toBe(true);
	});
});

describe('createRailFollow', () => {
	it('is due once for each current slide, and again when a part of its key changes', () => {
		const isDue = createRailFollow();
		expect(isDue(0, 100)).toBe(true);
		expect(isDue(0, 100)).toBe(false);
		expect(isDue(4, 100)).toBe(true);
		expect(isDue(4, 120)).toBe(true);
		expect(isDue(4)).toBe(true);
		expect(isDue(4)).toBe(false);
	});
});

describe('isSlideRailInsertKey', () => {
	it('inserts only on a bare unclaimed Enter', () => {
		for (const options of [
			{ metaKey: true },
			{ shiftKey: true },
			{ ctrlKey: true },
			{ altKey: true },
		]) {
			expect(isSlideRailInsertKey(new KeyboardEvent('keydown', { key: 'Enter', ...options }))).toBe(
				false,
			);
		}
		const event = new KeyboardEvent('keydown', { key: 'Enter', cancelable: true });
		expect(isSlideRailInsertKey(event)).toBe(true);
		event.preventDefault();
		expect(isSlideRailInsertKey(event)).toBe(false);
	});
});
