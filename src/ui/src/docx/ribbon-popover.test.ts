import { afterEach, describe, expect, it } from 'vitest';
import { closeRibbonPopover, mountPopover } from './ribbon-popover';

function setup() {
	const anchor = document.createElement('button');
	const other = document.createElement('input');
	const pop = document.createElement('div');
	const item = document.createElement('button');
	pop.append(item);
	document.body.append(anchor, other);
	return { anchor, other, pop, item };
}

const escape = (target: HTMLElement) =>
	target.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));

describe('ribbon popover Escape', () => {
	afterEach(() => {
		closeRibbonPopover();
		document.body.replaceChildren();
	});

	it('gives focus back to the anchor', () => {
		const { anchor, pop, item } = setup();
		mountPopover(anchor, pop, anchor);
		item.focus();
		escape(item);
		expect(pop.isConnected).toBe(false);
		expect(document.activeElement).toBe(anchor);
	});

	it('lets the opener place focus instead', () => {
		const { anchor, other, pop, item } = setup();
		mountPopover(anchor, pop, anchor, 'start', () => {
			other.focus();
			return true;
		});
		item.focus();
		escape(item);
		expect(pop.isConnected).toBe(false);
		expect(document.activeElement).toBe(other);
	});

	it('falls back to the anchor when the opener declines', () => {
		const { anchor, pop, item } = setup();
		mountPopover(anchor, pop, anchor, 'start', () => false);
		item.focus();
		escape(item);
		expect(document.activeElement).toBe(anchor);
	});
});
