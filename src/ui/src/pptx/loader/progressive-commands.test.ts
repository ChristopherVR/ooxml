// @vitest-environment happy-dom
/** The ribbon's deck-wide buttons and the progress line while the rest of a deck parses. */
import { afterEach, expect, it, vi } from 'vitest';

import type { PptxSlide } from 'ooxml-core/pptx';

import { createProgressiveDeckController } from '../render/controller/progressive-deck-controller';
import type { ProgressiveDeckController } from '../render/controller/progressive-deck-controller';
import { attachProgressiveChrome } from './progressive-chrome';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));
const idle = (deck: ProgressiveDeckController) =>
	vi.waitFor(() => expect(deck.isWaiting()).toBe(false), 4000);
const RECTS = [{}] as unknown as DOMRectList;

function attach(editing: () => boolean = () => false) {
	const root = document.createElement('div');
	root.innerHTML = `
		<div data-pptx-editor-chrome tabindex="-1">
			<div data-ribbon-group="design.themes">
				<div data-ribbon-control="design.themes.gallery">
					<button data-gallery-item="office" aria-label="Office">1</button>
					<button data-gallery-item="facet" aria-label="Facet">2</button>
					<button data-more aria-haspopup="true" aria-label="More">v</button>
				</div>
			</div>
			<div data-ribbon-group="design.customize">
				<button data-ribbon-control="design.customize.slideSize">Slide Size</button>
			</div>
			<div data-ribbon-group="home.slides">
				<button data-ribbon-control="home.slides.newSlide">New Slide</button>
			</div>
			<div data-ribbon-group="home.font"><button data-bold>Bold</button></div>
			<div data-pptx-inspector-card="background"></div>
		</div>`;
	document.body.append(root);
	const pressed: string[] = [];
	let slides: PptxSlide[] = [];
	for (const button of root.querySelectorAll('button')) {
		vi.spyOn(
			button.closest<HTMLElement>('[data-ribbon-control]') ?? button,
			'getClientRects',
		).mockReturnValue(RECTS);
		button.addEventListener('click', () => {
			pressed.push(button.getAttribute('aria-label') ?? button.textContent ?? '');
			// A theme changes the slides.
			if (button.dataset['galleryItem']) slides = controller.acceptSlides(slides, [...slides]);
		});
	}
	const controller = createProgressiveDeckController(48, undefined, editing);
	attachProgressiveChrome(
		root,
		controller,
		(key, values) => (values ? `${key} ${Object.values(values).join(' ')}` : key),
		async () => undefined,
	);
	const find = <T extends HTMLElement>(selector: string) => root.querySelector<T>(selector)!;
	return {
		controller,
		pressed,
		find,
		press: (selector: string) => find(selector).click(),
		notice: () => root.querySelector('[data-pptx-loading-slides] [role="status"]')?.textContent,
		cancel: () => find<HTMLButtonElement>('[data-pptx-loading-slides] button'),
		line: () => root.querySelector('[data-pptx-loading-slides]'),
	};
}

it('runs the last theme asked for once, when the deck is whole', async () => {
	const h = attach();
	h.press('[data-gallery-item="office"]');
	h.press('[data-gallery-item="facet"]');
	h.press('[data-ribbon-control="design.customize.slideSize"]');
	await settle();
	expect(h.pressed).toEqual([]);
	expect(h.notice()).toBe('pptx.viewer.loadingSlidesAsked Facet, Slide Size');
	h.controller.finish();
	await idle(h.controller);
	expect(h.pressed).toEqual(['Facet', 'Slide Size']);
	expect(h.line()).toBeNull();
	// Back to normal: a press does what it says.
	h.press('[data-gallery-item="office"]');
	expect(h.pressed.at(-1)).toBe('Office');
});

it('takes the waiting commands back with the Cancel button', async () => {
	const h = attach();
	expect(h.cancel().hidden).toBe(true);
	h.press('[data-gallery-item="office"]');
	await settle();
	expect(h.cancel().hidden).toBe(false);
	h.cancel().focus();
	h.cancel().click();
	await settle();
	expect(h.cancel().hidden).toBe(true);
	expect(h.notice()).toBe('');
	expect(document.activeElement).toBe(h.find('[data-pptx-editor-chrome]'));
	h.controller.finish();
	await settle();
	expect(h.pressed).toEqual([]);
});

it('answers a control that cannot be asked for with a notice', () => {
	const h = attach();
	h.press('[data-ribbon-control="home.slides.newSlide"]');
	expect(h.notice()).toBe('pptx.viewer.loadingSlidesUnavailable');
	h.press('[data-more]');
	expect(h.controller.getSnapshot().asked).toEqual([]);
	expect(h.pressed).toEqual([]);
	// The others are not held, and the inspector card of the whole deck cannot be reached.
	h.press('[data-bold]');
	expect(h.pressed).toEqual(['Bold']);
	expect(h.find('[data-pptx-inspector-card]').inert).toBe(true);
});

it('keeps a text being edited focused, and leaves Tab and shortcuts alone', () => {
	const h = attach();
	const send = (event: Event) => {
		h.find('[data-gallery-item="office"]').dispatchEvent(event);
		return event.defaultPrevented;
	};
	const key = (init: KeyboardEventInit) =>
		send(
			new KeyboardEvent('keydown', { bubbles: true, cancelable: true, composed: true, ...init }),
		);
	expect(send(new MouseEvent('mousedown', { bubbles: true, cancelable: true }))).toBe(true);
	expect(key({ key: 'ArrowRight' })).toBe(true);
	expect(key({ key: 'Tab' })).toBe(false);
	expect(key({ key: 's', ctrlKey: true })).toBe(false);
	// The browser turns this one into the click.
	expect(key({ key: 'Enter' })).toBe(false);
});

it('frees the ribbon at the end, while a command still waits for the text being edited', async () => {
	let editing = true;
	const h = attach(() => editing);
	h.press('[data-gallery-item="office"]');
	h.controller.finish();
	await settle();
	expect(h.pressed).toEqual([]);
	expect(h.notice()).toBe('pptx.viewer.loadingSlidesAsked Office');
	expect(h.find('[data-pptx-inspector-card]').inert).toBe(false);
	editing = false;
	await idle(h.controller);
	expect(h.pressed).toEqual(['Office']);
	expect(h.line()).toBeNull();
});

it('tells a screen reader which held buttons wait and which are unavailable', async () => {
	const h = attach();
	const marks = (selector: string) => {
		const button = h.find(selector);
		return [button.getAttribute('aria-disabled'), button.getAttribute('aria-description')];
	};
	const theme = '[data-gallery-item="office"]';
	const newSlide = '[data-ribbon-control="home.slides.newSlide"]';
	await vi.waitFor(() => expect(marks(newSlide)).toEqual(['true', null]));
	expect(marks(theme)).toEqual([null, 'pptx.viewer.loadingSlidesQueued']);
	expect(marks('[data-more]')).toEqual(['true', null]);
	expect(marks('[data-bold]')).toEqual([null, null]);
	// It still answers a press.
	h.press(newSlide);
	expect(h.notice()).toBe('pptx.viewer.loadingSlidesUnavailable');
	h.controller.finish();
	for (const selector of [theme, newSlide, '[data-more]']) {
		expect(marks(selector)).toEqual([null, null]);
	}
});

/** A ribbon that draws only the selected tab, a moment after it was selected, as every binding's. */
function attachTabs(start: keyof typeof TABS) {
	const root = document.createElement('div');
	const row = document.createElement('pptx-ui-ribbon-tabs');
	const body = document.createElement('div');
	root.append(row, body);
	document.body.append(root);
	// Another file of this worker may have defined the real row, which has a shadow tree of its own.
	const drawn = document.createElement('div');
	row.append(drawn);
	const tabs = drawn.attachShadow({ mode: 'open' });
	Object.defineProperty(row, 'shadowRoot', { value: tabs });
	tabs.innerHTML = Object.keys(TABS)
		.map((tab) => `<button role="tab" data-tab="${tab}">${tab}</button>`)
		.join('');
	const buttons = [...tabs.querySelectorAll<HTMLElement>('button')];
	let selected = '';
	const select = async (tab: string) => {
		selected = tab;
		for (const button of buttons) {
			button.setAttribute('aria-selected', String(button.dataset['tab'] === tab));
		}
		await new Promise((resolve) => setTimeout(resolve, 5));
		body.innerHTML = TABS[selected as keyof typeof TABS];
	};
	for (const button of buttons) {
		button.addEventListener('click', () => void select(button.dataset['tab'] ?? ''));
	}
	const done: string[] = [];
	let slides: PptxSlide[] = [];
	body.addEventListener('click', (event) => {
		const button = event.target as HTMLElement;
		if (!button.dataset['galleryItem']) {
			done.push(button.textContent ?? '');
			return;
		}
		// The theme part is written first, and the slides change after that.
		setTimeout(() => {
			slides = controller.acceptSlides(slides, [...slides]);
			done.push('theme');
		}, 30);
	});
	const controller = createProgressiveDeckController(48);
	attachProgressiveChrome(
		root,
		controller,
		(key, values) => (values ? `${key} ${Object.values(values).join(' ')}` : key),
		async () => undefined,
	);
	return {
		controller,
		done,
		select,
		start: () => select(start),
		tab: () => selected,
		/** Select the tab of a held control, and press it. */
		ask: async (tab: keyof typeof TABS, selector: string) => {
			await select(tab);
			await settle();
			body.querySelector<HTMLElement>(selector)!.click();
		},
		line: () => root.querySelector('[data-pptx-loading-slides]'),
	};
}
const TABS = {
	home: '<div data-ribbon-group="home.font"><button>Bold</button></div>',
	insert:
		'<div data-ribbon-group="insert.text">' +
		'<button data-ribbon-control="insert.text.headerFooter">Header</button></div>',
	design:
		'<div data-ribbon-group="design.themes"><div data-ribbon-control="design.themes.gallery">' +
		'<button data-gallery-item="facet">Facet</button></div></div>' +
		'<div data-ribbon-group="design.customize">' +
		'<button data-ribbon-control="design.customize.slideSize">Slide Size</button></div>',
};
const THEME = ['design', '[data-gallery-item]'] as const;

it.each([
	['home', ['design', '[data-ribbon-control="design.customize.slideSize"]'], 'Slide Size'],
	['home', ['insert', '[data-ribbon-control="insert.text.headerFooter"]'], 'Header'],
	['insert', ['insert', '[data-ribbon-control="insert.text.headerFooter"]'], 'Header'],
] as const)('runs two commands of other tabs in turn, from %s', async (start, second, name) => {
	const h = attachTabs(start);
	await h.ask(...THEME);
	await h.ask(second[0], second[1]);
	await h.start();
	h.controller.finish();
	await idle(h.controller);
	expect(h.done).toEqual(['theme', name]);
	expect(h.tab()).toBe(second[0]);
	expect(h.line()).toBeNull();
});

it('says which command could not run, until the line is closed', async () => {
	const h = attachTabs('home');
	await h.ask('design', '[data-ribbon-control="design.customize.slideSize"]');
	await h.start();
	const save = vi.fn();
	void h.controller.whenSettled()?.then(save);
	const { design } = TABS;
	TABS.design = '';
	try {
		h.controller.finish();
		await idle(h.controller);
	} finally {
		TABS.design = design;
	}
	expect(save).toHaveBeenCalledOnce();
	expect(h.line()?.textContent).toContain('pptx.viewer.loadingSlidesMissed Slide Size');
	const close = h.line()!.querySelector('button')!;
	expect(close.textContent).toBe('pptx.common.close');
	close.click();
	expect(h.line()).toBeNull();
});
