// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { createDocument } from 'ooxml-core/docx';
import { openColorGridPopover } from './ribbon-color-grid';

const grid = () => document.querySelector('.color-grid office-ui-color-grid')!.shadowRoot!;

describe('colour grid', () => {
	it('shows the variants Office derives: white darkens, black lightens, colours do both', () => {
		const host = document.createElement('div');
		document.body.append(host);
		const anchor = document.createElement('button');
		host.append(anchor);
		openColorGridPopover(anchor, () => {});
		const column = (index: number) =>
			[...grid().querySelectorAll<HTMLElement>('[data-source="theme"]')]
				.filter((swatch) => swatch.dataset.column === String(index))
				.map((swatch) => swatch.dataset.color);
		// As Word saves them: White, Darker 50% is themeShade 80 (808080), Black, Lighter 50% is
		// themeTint 80 (7F7F7F).
		expect(column(0)[5]).toBe('#808080');
		expect(column(1)[1]).toBe('#7f7f7f');
		// Accent 1 as Word shows it: Lighter 80%, 60%, 40%, then Darker 25% and 50%.
		expect(column(4)).toEqual(['#4472c4', '#d9e2f3', '#b4c6e7', '#8eaadb', '#2f5496', '#1f3864']);
		anchor.click();
		host.remove();
	});

	it('lists 60 theme swatches and 10 standard ones, and reports the chosen colour', () => {
		const host = document.createElement('div');
		document.body.append(host);
		const anchor = document.createElement('button');
		host.append(anchor);
		const chosen: string[] = [];
		openColorGridPopover(anchor, (value) => chosen.push(value), { noneLabel: 'No Color' });
		expect(grid().querySelectorAll('[data-source="theme"]')).toHaveLength(60);
		expect(grid().querySelectorAll('[data-source="standard"]')).toHaveLength(10);
		grid().querySelector<HTMLButtonElement>('[aria-label="Purple"]')!.click();
		expect(chosen).toEqual(['#7030a0']);
		expect(document.querySelector('.color-grid')).toBeNull();
		openColorGridPopover(anchor, (value) => chosen.push(value), { noneLabel: 'No Color' });
		grid().querySelector<HTMLButtonElement>('[data-command="none"]')!.click();
		expect(chosen.at(-1)).toBe('none');
		// A variant is named after its column and reports its own colour.
		openColorGridPopover(anchor, (value) => chosen.push(value));
		expect(grid().querySelector('[data-command="none"]')).toBeNull();
		const tint = grid().querySelectorAll<HTMLButtonElement>('[aria-label="Blue, Accent 1"]')[1]!;
		tint.click();
		expect(chosen.at(-1)).toBe('#d9e2f3');
		host.remove();
	});

	it('focuses a swatch on open and gives Escape back to the caret button', () => {
		const host = document.createElement('div');
		document.body.append(host);
		const anchor = document.createElement('button');
		host.append(anchor);
		openColorGridPopover(anchor, () => {});
		const picker = document.querySelector('.color-grid office-ui-color-grid')!;
		expect(document.activeElement).toBe(picker);
		expect(grid().activeElement?.getAttribute('role')).toBeTruthy();
		const escape = new KeyboardEvent('keydown', {
			key: 'Escape',
			bubbles: true,
			composed: true,
			cancelable: true,
		});
		grid().activeElement!.dispatchEvent(escape);
		expect(escape.defaultPrevented).toBe(true);
		expect(document.querySelector('.color-grid')).toBeNull();
		expect(document.activeElement).toBe(anchor);
		host.remove();
	});

	it('closes when the window resizes, handing focus back to the caret button', () => {
		const host = document.createElement('div');
		document.body.append(host);
		const anchor = document.createElement('button');
		host.append(anchor);
		openColorGridPopover(anchor, () => {});
		window.dispatchEvent(new Event('resize'));
		expect(document.querySelector('.color-grid')).toBeNull();
		expect(document.activeElement).toBe(anchor);
		expect(anchor.hasAttribute('aria-expanded')).toBe(false);
		host.remove();
	});

	it('shows the document theme and reports the theme reference Word stores', () => {
		const host = document.createElement('div');
		document.body.append(host);
		const anchor = document.createElement('button');
		host.append(anchor);
		const theme = structuredClone(createDocument().theme) ?? {
			colors: {},
			colorMapping: {},
			fonts: { major: {}, minor: {} },
		};
		theme.colors = { ...theme.colors, accent1: '196B24', dk1: '000000', lt1: 'FFFFFF' };
		// The editor answers the grid's request for its theme.
		host.addEventListener('docx-document-theme', (event) => {
			(event as CustomEvent<{ theme?: unknown }>).detail.theme = theme;
		});
		const chosen: unknown[][] = [];
		openColorGridPopover(anchor, (...args) => chosen.push(args));
		const accent = [...grid().querySelectorAll<HTMLButtonElement>('[data-source="theme"]')].filter(
			(swatch) => swatch.dataset.column === '4',
		);
		expect(accent[0]!.dataset.color).toBe('#196b24');
		accent[1]!.click();
		expect(chosen).toEqual([[accent[1]!.dataset.color, { token: 'accent1', tint: 0x33 / 255 }]]);
		openColorGridPopover(anchor, (...args) => chosen.push(args));
		grid().querySelector<HTMLButtonElement>('[aria-label="Purple"]')!.click();
		expect(chosen.at(-1)).toEqual(['#7030a0', undefined]);
		host.remove();
	});
});
