import { afterEach, describe, expect, it, vi } from 'vitest';
import { closeRibbonPopover, openList, openMenu } from './popover';

afterEach(() => {
	closeRibbonPopover();
	document.body.innerHTML = '';
});

describe('ribbon popover focus', () => {
	it('restores a focused menu to its trigger before running the chosen command', () => {
		const host = document.createElement('div');
		document.body.append(host);
		const root = host.attachShadow({ mode: 'open' });
		const anchor = document.createElement('button');
		root.append(anchor);
		anchor.focus();
		const run = vi.fn(() => {
			expect(root.activeElement).toBe(anchor);
		});
		const menu = openMenu(anchor, [{ label: 'Clear', run }])!;
		expect(root.activeElement).toBe(menu.querySelector('button'));
		menu.querySelector('button')!.click();
		expect(run).toHaveBeenCalledOnce();
		expect(root.activeElement).toBe(anchor);
	});
	it('leaves focus on an outside control when closing an unfocused menu', () => {
		const anchor = document.createElement('button');
		const outside = document.createElement('input');
		document.body.append(anchor, outside);
		openMenu(anchor, [{ label: 'Clear', run() {} }]);
		outside.focus();
		closeRibbonPopover();
		expect(document.activeElement).toBe(outside);
	});
	it('closes when the window resizes, handing focus back to the trigger', () => {
		const anchor = document.createElement('button');
		document.body.append(anchor);
		openMenu(anchor, [{ label: 'Clear', run() {} }]);
		window.dispatchEvent(new Event('resize'));
		expect(document.querySelector('.ribbon-menu-list')).toBeNull();
		expect(document.activeElement).toBe(anchor);
		expect(anchor.getAttribute('aria-expanded')).toBe('false');
	});
	it('gives focus back to the combo box, not its wrapper, when a list closes', () => {
		const host = document.createElement('div');
		document.body.append(host);
		const root = host.attachShadow({ mode: 'open' });
		const wrap = document.createElement('div');
		const input = document.createElement('input');
		wrap.append(input);
		root.append(wrap);
		input.focus();
		openList(wrap, [{ value: 'Arial', label: 'Arial' }], 'Arial', () => {}, { expanded: input });
		expect(input.getAttribute('aria-expanded')).toBe('true');
		expect(root.activeElement?.getAttribute('role')).toBe('option');
		document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		expect(root.activeElement).toBe(input);
		expect(input.getAttribute('aria-expanded')).toBe('false');
	});
});
