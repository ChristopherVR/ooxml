// @vitest-environment happy-dom
/** The ribbon's deck-wide buttons and the progress line while the rest of a deck parses. */
import { afterEach, expect, it, vi } from 'vitest';

import { createProgressiveDeckController } from '../render/controller/progressive-deck-controller';
import { attachProgressiveChrome } from './progressive-chrome';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));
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
	for (const button of root.querySelectorAll('button')) {
		vi.spyOn(
			button.closest<HTMLElement>('[data-ribbon-control]') ?? button,
			'getClientRects',
		).mockReturnValue(RECTS);
		button.addEventListener('click', () =>
			pressed.push(button.getAttribute('aria-label') ?? button.textContent ?? ''),
		);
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
	await settle();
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
	await vi.waitFor(() => expect(h.pressed).toEqual(['Office']));
	expect(h.line()).toBeNull();
});
