// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import type { PowerPointViewerAPI } from '../../types';
import { resolveCustomization } from './customization-resolve';
import { attachRibbonControlRegions } from './ribbon-control-regions';
import type { AttachedRibbonControls } from './ribbon-control-regions';
import type {
	RibbonControlRegionBase,
	RibbonControlRegionContext,
} from './ribbon-control-regions-types';
import { ribbonCustomizationCss } from './ribbon-control-visibility';

const base: RibbonControlRegionBase = {
	viewer: {} as PowerPointViewerAPI,
	mode: 'edit',
	canEdit: true,
	activeSlideIndex: 0,
	slideCount: 1,
	selectedElementIds: [],
	locale: 'en',
};

let root: HTMLElement;
let attached: AttachedRibbonControls;
let contexts: RibbonControlRegionContext[];
const unmounted = vi.fn();

const renderer = (container: HTMLElement, context: RibbonControlRegionContext) => {
	contexts.push(context);
	container.textContent = 'host';
	return { update: (next: RibbonControlRegionContext) => contexts.push(next), destroy: unmounted };
};
const observed = () => new Promise((resolve) => setTimeout(resolve));
const bold = () => root.querySelector<HTMLButtonElement>('[data-ribbon-control="home.font.bold"]')!;
const hosts = () => root.querySelectorAll('[data-pptx-region="ribbon.home.font.bold"]');

beforeEach(() => {
	contexts = [];
	unmounted.mockClear();
	root = document.createElement('div');
	root.innerHTML =
		'<div class="group"><button data-ribbon-control="home.font.bold">B</button><i></i></div>';
	document.body.append(root);
	attached = attachRibbonControlRegions(root);
	attached.update(new Map([['home.font.bold', renderer]]), base);
});
afterEach(() => {
	attached.destroy();
	root.remove();
});

describe('replaced ribbon controls', () => {
	it('mounts beside the built-in and marks it for the ribbon stylesheet', () => {
		expect(bold().nextElementSibling).toBe(hosts()[0]);
		expect(bold().hasAttribute('data-pptx-control-replaced')).toBe(true);
		const resolved = resolveCustomization({
			ribbon: { controls: { 'home.font.bold': renderer } },
		});
		expect(ribbonCustomizationCss(resolved, 'one')).toContain(
			'[data-pptx-ribbon-scope="one"] [data-pptx-control-replaced]',
		);
	});

	it('runs the built-in command, and follows its state', async () => {
		const click = vi.fn();
		bold().addEventListener('click', click);
		expect(contexts.at(-1)).toMatchObject({ disabled: false, pressed: false });
		expect(contexts.at(-1)!.run()).toBe(true);
		expect(click).toHaveBeenCalledOnce();
		bold().setAttribute('aria-pressed', 'true');
		await observed();
		expect(contexts.at(-1)).toMatchObject({ pressed: true });
		bold().disabled = true;
		await observed();
		expect(contexts.at(-1)).toMatchObject({ disabled: true });
		expect(contexts.at(-1)!.run()).toBe(false);
		expect(click).toHaveBeenCalledOnce();
	});

	it('is disabled while a group around the built-in is held', async () => {
		const group = root.querySelector<HTMLElement>('.group')!;
		const click = vi.fn();
		bold().addEventListener('click', click);
		group.setAttribute('inert', '');
		await observed();
		expect(contexts.at(-1)).toMatchObject({ disabled: true });
		expect(contexts.at(-1)!.run()).toBe(false);
		expect(click).not.toHaveBeenCalled();
		group.removeAttribute('inert');
		await observed();
		expect(contexts.at(-1)).toMatchObject({ disabled: false });
	});

	it('leaves the built-in in place of a renderer that throws, until another one is given', () => {
		const error = vi.spyOn(console, 'error').mockImplementation(() => undefined);
		const broken = vi.fn((container: HTMLElement) => {
			container.textContent = 'half';
			throw new Error('no');
		});
		attached.update(new Map([['home.font.bold', broken]]), base);
		expect(bold().hasAttribute('data-pptx-control-replaced')).toBe(false);
		expect(hosts()[0]?.textContent).toBe('');
		attached.update(new Map([['home.font.bold', broken]]), { ...base, activeSlideIndex: 1 });
		expect(broken).toHaveBeenCalledOnce();
		attached.update(new Map([['home.font.bold', renderer]]), base);
		expect(bold().hasAttribute('data-pptx-control-replaced')).toBe(true);
		expect(hosts()[0]?.textContent).toBe('host');
		error.mockRestore();
	});

	it('does not run a control that opens a menu', () => {
		bold().setAttribute('aria-haspopup', 'menu');
		expect(contexts.at(-1)!.run()).toBe(false);
	});

	it('follows a ribbon that is drawn again', async () => {
		root.querySelector('.group')!.remove();
		await observed();
		expect(unmounted).toHaveBeenCalledOnce();
		const button = document.createElement('button');
		button.dataset.ribbonControl = 'home.font.bold';
		root.append(button);
		await observed();
		expect(hosts()).toHaveLength(1);
		expect(button.nextElementSibling).toBe(hosts()[0]);
	});

	it('brings the built-in back', () => {
		attached.update(new Map(), base);
		expect(hosts()).toHaveLength(0);
		expect(unmounted).toHaveBeenCalledOnce();
		expect(bold().hasAttribute('data-pptx-control-replaced')).toBe(false);
	});
});

describe('resolved ribbon controls', () => {
	const controls = { 'home.font.bold': renderer };

	it('keeps a known id and drops an unknown one', () => {
		const resolved = resolveCustomization({
			// A host without type checks can pass any id.
			ribbon: { controls: { ...controls, ['home.font.nothing' as string]: renderer } },
		});
		expect([...resolved.ribbonControls.keys()]).toEqual(['home.font.bold']);
	});

	it.each([{ hiddenButtons: ['home.font.bold'] }, { hiddenGroups: ['home.font'] }] as const)(
		'lets hiding win: %o',
		(hidden) => {
			const resolved = resolveCustomization({ ribbon: { controls, ...hidden } });
			expect(resolved.ribbonControls.size).toBe(0);
		},
	);
});
