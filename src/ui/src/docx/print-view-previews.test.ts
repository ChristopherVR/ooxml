import { afterEach, describe, expect, it } from 'vitest';
import css from './styles/print.css?raw';

afterEach(() => {
	document.head.replaceChildren();
	document.body.replaceChildren();
});

/** The continuous surface as the parts controller builds it: header preview, paper, footer preview. */
function canvas(printView: boolean): HTMLElement {
	const style = document.createElement('style');
	style.textContent = css;
	document.head.append(style);
	const main = document.createElement('main');
	main.className = 'dve-canvas';
	main.toggleAttribute('data-print-view', printView);
	for (const name of ['dve-header', 'dve-paper', 'dve-footer', 'dve-notes-container']) {
		const part = document.createElement(name === 'dve-paper' ? 'div' : 'section');
		part.className = name;
		main.append(part);
	}
	document.body.append(main);
	return main;
}

const display = (main: HTMLElement, name: string) =>
	getComputedStyle(main.querySelector(`.${name}`)!).display;

describe('header and footer previews in Print Layout', () => {
	it('hides the continuous surface previews, since every page draws its own', () => {
		// The Draft previews stayed above the first page in Print Layout: the header and footer
		// showed twice, once with labels above the pages and once on each page.
		const main = canvas(true);
		expect(display(main, 'dve-header')).toBe('none');
		expect(display(main, 'dve-footer')).toBe('none');
		expect(display(main, 'dve-notes-container')).toBe('none');
	});

	it('keeps a preview that hosts the open story editor', () => {
		// Insert > Header > Edit Header and the Header & Footer options open the editor there.
		const main = canvas(true);
		const slot = document.createElement('div');
		slot.className = 'dve-header-footer-slot dve-header-footer-editing';
		main.querySelector('.dve-header')!.append(slot);
		expect(display(main, 'dve-header')).not.toBe('none');
		expect(display(main, 'dve-footer')).toBe('none');
	});

	it('keeps them in Draft, which has no pages', () => {
		const main = canvas(false);
		expect(display(main, 'dve-header')).not.toBe('none');
		expect(display(main, 'dve-footer')).not.toBe('none');
	});
});
