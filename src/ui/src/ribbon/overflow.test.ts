// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { createRibbonOverflow, type RibbonOverflowOptions } from './overflow';

const options = {
	icon: (doc, name) => Object.assign(doc.createElement('i'), { textContent: name }),
	groupIcons: { Font: 'font' },
	fallbackIcon: 'more',
	ribbon: '.ribbon',
	command: 'button[data-command]',
} satisfies RibbonOverflowOptions;
const overflow = createRibbonOverflow(options);

/** jsdom has no layout: a panel that is `room` wide holding groups of 100 that overflow it. */
function panel(room: number, collapsedWidth = 40, widths = [100, 100]) {
	const ribbon = document.createElement('div');
	ribbon.className = 'ribbon';
	const el = document.createElement('div');
	el.className = 'ribbon-panel';
	const define = (node: HTMLElement, props: Record<string, () => number>) => {
		for (const [key, get] of Object.entries(props)) Object.defineProperty(node, key, { get });
	};
	const groups = widths.map((width, index) => {
		const label = ['Font', 'Styles', 'Editing', 'View'][index] ?? String(index);
		const group = document.createElement('div');
		group.className = 'ribbon-group';
		group.dataset.label = label;
		group.dataset.caption = label;
		const run = document.createElement('button');
		run.dataset.command = 'x';
		group.append(run);
		define(group, {
			offsetWidth: () => (group.hasAttribute('data-collapsed') ? collapsedWidth : width),
		});
		el.append(group);
		return group;
	});
	define(el, {
		clientWidth: () => room,
		scrollWidth: () => groups.reduce((sum, group) => sum + group.offsetWidth, 0),
	});
	ribbon.append(el);
	document.body.append(ribbon);
	return { el, groups };
}

afterEach(() => {
	overflow.close();
	document.body.replaceChildren();
});

describe('ribbon overflow', () => {
	it('folds groups from the right until the panel fits, naming the button after the group', () => {
		const { el, groups } = panel(150);
		overflow.fitPanel(el);
		expect(groups.map((group) => group.hasAttribute('data-collapsed'))).toEqual([false, true]);
		const button = groups[1]!.querySelector<HTMLButtonElement>('.ribbon-overflow-button')!;
		expect(button.getAttribute('aria-label')).toBe('Styles');
		expect(button.querySelector('i')?.textContent).toBe('more');
	});

	it('shows the folded controls in a dropdown and puts them back on close', () => {
		const { el, groups } = panel(150);
		overflow.fitPanel(el);
		const group = groups[1]!;
		const run = group.querySelector<HTMLButtonElement>('[data-command]')!;
		const toggle = group.querySelector<HTMLButtonElement>('.ribbon-overflow-button')!;
		toggle.click();
		const pop = document.querySelector('.ribbon-overflow-panel')!;
		expect(pop.contains(run)).toBe(true);
		run.focus();
		overflow.close();
		expect(group.contains(run)).toBe(true);
		expect(document.activeElement).toBe(toggle);
		expect(document.querySelector('.ribbon-overflow-panel')).toBeNull();
	});

	it('gives a dropdown its natural width and widens it when its controls overflow', () => {
		const natural = createRibbonOverflow({ ...options, naturalWidth: true });
		const { el, groups } = panel(150);
		natural.fitPanel(el);
		const toggle = groups[1]!.querySelector<HTMLButtonElement>('.ribbon-overflow-button')!;
		toggle.click();
		expect(document.querySelector<HTMLElement>('.ribbon-overflow-content')!.style.width).toBe(
			'100px',
		);
		natural.close();
		const scroll = Object.getOwnPropertyDescriptor(Element.prototype, 'scrollWidth')!;
		Object.defineProperty(HTMLElement.prototype, 'scrollWidth', {
			configurable: true,
			get: () => 130,
		});
		try {
			toggle.click();
			expect(document.querySelector<HTMLElement>('.ribbon-overflow-content')!.style.width).toBe(
				'130px',
			);
		} finally {
			delete (HTMLElement.prototype as { scrollWidth?: number }).scrollWidth;
			Object.defineProperty(Element.prototype, 'scrollWidth', scroll);
		}
		natural.close();
	});

	it('keeps a preferred group expanded while a sibling can fold to make room', () => {
		const { el, groups } = panel(150);
		const preferred = createRibbonOverflow({
			...options,
			preferExpanded: (group) => group.dataset.label === 'Styles',
		});
		preferred.fitPanel(el);
		expect(groups.map((group) => group.hasAttribute('data-collapsed'))).toEqual([true, false]);
	});

	it('folds a lower-priority group first even if overflow is only one pixel', () => {
		const { el, groups } = panel(199);
		createRibbonOverflow({
			...options,
			groupPriority: (group) => Number(group.dataset.label === 'Styles'),
		}).fitPanel(el);
		expect(groups.map((group) => group.hasAttribute('data-collapsed'))).toEqual([true, false]);
		expect(el.scrollWidth).toBeLessThanOrEqual(el.clientWidth);
	});

	it('keeps groups expanded when folding them saves no space', () => {
		const { el, groups } = panel(150, 100);
		overflow.fitPanel(el);
		expect(groups.some((group) => group.hasAttribute('data-collapsed'))).toBe(false);
	});

	it('restores a narrow group when folding a wide group frees enough room', () => {
		const { el, groups } = panel(170, 40, [160, 70]);
		overflow.fitPanel(el);
		expect(groups.map((group) => group.hasAttribute('data-collapsed'))).toEqual([true, false]);
	});

	it('restores a wider left group before a narrower group preferred during folding', () => {
		const { el, groups } = panel(250, 40, [120, 160, 70, 70]);
		const preferred = createRibbonOverflow({
			...options,
			preferExpanded: (group) => ['Styles', 'Editing'].includes(group.dataset.label ?? ''),
		});
		preferred.fitPanel(el);
		expect(groups.map((group) => group.hasAttribute('data-collapsed'))).toEqual([
			false,
			true,
			true,
			true,
		]);
	});

	it('never restores a lower priority while a higher priority stays folded', () => {
		const { el, groups } = panel(200, 40, [120, 160, 70, 70]);
		createRibbonOverflow({
			...options,
			groupPriority: (group) => Number(group.dataset.label === 'Styles'),
		}).fitPanel(el);
		// Folding Styles frees room for Editing, but Editing folds before Styles, so it stays folded.
		expect(groups.map((group) => group.hasAttribute('data-collapsed'))).toEqual([
			true,
			true,
			true,
			true,
		]);
	});

	it('consumes Escape while closing a dropdown from outside the ribbon', () => {
		const { el, groups } = panel(150);
		overflow.fitPanel(el);
		const toggle = groups[1]!.querySelector<HTMLButtonElement>('.ribbon-overflow-button')!;
		const editor = document.createElement('button');
		document.body.append(editor);
		editor.focus();
		let received = 0;
		editor.addEventListener('keydown', () => received++);
		toggle.click();
		const press = () =>
			editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', cancelable: true }));
		expect(press()).toBe(false);
		expect(document.querySelector('.ribbon-overflow-panel')).toBeNull();
		expect(document.activeElement).toBe(toggle);
		expect(received).toBe(0);
		expect(press()).toBe(true);
		expect(received).toBe(1);
	});

	it('ends the dropdown on a command but keeps it open for a button that opens a popup', async () => {
		const { el, groups } = panel(150);
		overflow.fitPanel(el);
		const group = groups[1]!;
		const run = group.querySelector<HTMLButtonElement>('[data-command]')!;
		const gallery = document.createElement('button');
		gallery.dataset.command = 'gallery';
		gallery.setAttribute('aria-haspopup', 'dialog');
		group.append(gallery);
		const toggle = group.querySelector<HTMLButtonElement>('.ribbon-overflow-button')!;
		const tick = () => new Promise((done) => setTimeout(done, 0));
		toggle.click();
		gallery.click();
		await tick();
		expect(document.querySelector('.ribbon-overflow-panel')?.contains(gallery)).toBe(true);
		run.click();
		await tick();
		expect(document.querySelector('.ribbon-overflow-panel')).toBeNull();
		expect(group.contains(gallery)).toBe(true);
	});

	it('leaves a panel that already fits alone', () => {
		const { el, groups } = panel(500);
		overflow.fitPanel(el);
		expect(groups.some((group) => group.hasAttribute('data-collapsed'))).toBe(false);
	});

	it('closes an open dropdown when the window resizes', () => {
		const { el, groups } = panel(150);
		overflow.fitPanel(el);
		const group = groups[1]!;
		group.querySelector<HTMLButtonElement>('.ribbon-overflow-button')!.click();
		expect(document.querySelector('.ribbon-overflow-panel')).not.toBeNull();
		window.dispatchEvent(new Event('resize'));
		expect(document.querySelector('.ribbon-overflow-panel')).toBeNull();
		expect(group.querySelector('[data-command]')).not.toBeNull();
	});

	it('leaves Escape to a popover opened from the dropdown', () => {
		const { el, groups } = panel(150);
		overflow.fitPanel(el);
		groups[1]!.querySelector<HTMLButtonElement>('.ribbon-overflow-button')!.click();
		const picker = document.createElement('div');
		picker.className = 'ribbon-popover';
		document.body.append(picker);
		document.body.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }),
		);
		expect(document.querySelector('.ribbon-overflow-panel')).not.toBeNull();
		picker.remove();
		document.body.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }),
		);
		expect(document.querySelector('.ribbon-overflow-panel')).toBeNull();
	});

	it('widens a dropdown until a row that wrapped below its fixed height is back in view', () => {
		const natural = createRibbonOverflow({ ...options, naturalWidth: true });
		const { el, groups } = panel(150);
		natural.fitPanel(el);
		const width = (node: HTMLElement) => parseFloat(node.style.width) || 0;
		const content = (node: HTMLElement) => node.classList.contains('ribbon-overflow-content');
		const props = {
			offsetWidth(this: HTMLElement) {
				return content(this) ? width(this) : 0;
			},
			// Two rows fit at 140 pixels or more; anything narrower wraps a third row below.
			scrollHeight(this: HTMLElement) {
				return content(this) && width(this) < 140 ? 120 : 84;
			},
			clientHeight(this: HTMLElement) {
				return content(this) ? 84 : 0;
			},
		};
		const saved = Object.keys(props).map(
			(key) => [key, Object.getOwnPropertyDescriptor(HTMLElement.prototype, key)] as const,
		);
		for (const [key, get] of Object.entries(props))
			Object.defineProperty(HTMLElement.prototype, key, { configurable: true, get });
		try {
			groups[1]!.querySelector<HTMLButtonElement>('.ribbon-overflow-button')!.click();
			const box = document.querySelector<HTMLElement>('.ribbon-overflow-content')!;
			expect(width(box)).toBeGreaterThanOrEqual(140);
			expect(width(box)).toBeLessThan(164);
		} finally {
			for (const [key, descriptor] of saved)
				if (descriptor) Object.defineProperty(HTMLElement.prototype, key, descriptor);
				else delete (HTMLElement.prototype as unknown as Record<string, unknown>)[key];
		}
		natural.close();
	});

	it('gives the button focus when a mouse opens the dropdown with nothing focused', () => {
		const { el, groups } = panel(150);
		overflow.fitPanel(el);
		(document.activeElement as HTMLElement | null)?.blur();
		const toggle = groups[1]!.querySelector<HTMLButtonElement>('.ribbon-overflow-button')!;
		toggle.click();
		expect(document.activeElement).toBe(toggle);
	});
});
