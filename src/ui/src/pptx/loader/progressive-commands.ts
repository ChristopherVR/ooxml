/**
 * The ribbon's deck-wide buttons while the rest of a long deck parses. They stay on the ribbon,
 * greyed: one that is a whole command (a theme, Header & Footer) is run once the deck is whole
 * (`ProgressiveDeckController.ask`), and any other press answers that it is not available yet.
 * Every binding tags its ribbon with the same ids, so one listener on the viewer's root serves all.
 *
 * @module loader/progressive-commands
 */
import { RIBBON_SEARCH_COMMAND_PREFIX } from '../render/command-search-ribbon';
import type { ProgressiveDeckController } from '../render/controller/progressive-deck-controller';
import type { RibbonControlId } from '../render/customization/ribbon-control-ids';
import { runRibbonControl } from '../web-components/ribbon-command-run';
import { ribbonTabButtons } from '../web-components/ribbon-tabs';

/** Galleries that change the whole deck with one press of a tile. */
const GALLERIES: ReadonlySet<string> = new Set<RibbonControlId>([
	'design.themes.gallery',
	'design.variants.gallery',
]);
/** Buttons that open the dialog or pane of a deck-wide command. Only the last one asked for opens. */
const OPENERS: ReadonlySet<string> = new Set<RibbonControlId>([
	'design.customize.slideSize',
	'insert.text.headerFooter',
	'insert.text.dateTime',
	'insert.text.slideNumber',
	'slideShow.setUp.setUpSlideShow',
]);

/** What a press, a value change or a hover preview of a held control would arrive as. */
const EVENTS = [
	'pointerdown',
	'pointerup',
	'mousedown',
	'mouseup',
	'click',
	'dblclick',
	'contextmenu',
	'keydown',
	'beforeinput',
	'gallery-preview',
] as const;

const isElement = (target: EventTarget): target is HTMLElement =>
	(target as Partial<Node>).nodeType === 1;

/**
 * Answer for the controls in `held` until the returned function is called. `unavailable` tells the
 * user that a control has to wait for the deck.
 */
export function holdDeckCommands(
	root: HTMLElement,
	held: ReadonlyMap<HTMLElement, string>,
	controller: ProgressiveDeckController,
	unavailable: () => void,
): () => void {
	const press = (path: readonly HTMLElement[]): void => {
		const button = path.find((element) =>
			element.matches('button, [role="button"], [role="option"]'),
		);
		if (!button || button.matches(':disabled, [aria-disabled="true"]')) return;
		const id = path
			.map((element) => element.dataset['ribbonControl'])
			.find((control) => control !== undefined && (GALLERIES.has(control) || OPENERS.has(control)));
		const item = button.dataset['galleryItem'];
		if (!id || button.hasAttribute('aria-haspopup') || (GALLERIES.has(id) && !item)) {
			unavailable();
			return;
		}
		const label = (button.getAttribute('aria-label') ?? button.textContent ?? '').trim();
		controller.ask(item ? id : 'open', label.slice(0, 80), () => {
			const before = ribbonTabButtons(root).find(
				(tab) => tab.getAttribute('aria-selected') === 'true',
			);
			runRibbonControl(root, RIBBON_SEARCH_COMMAND_PREFIX + id, {
				item,
				pressed: (found) => {
					if (!found) console.warn(`[pptx-viewer] ${label} did not run: it is not available.`);
					// A picked theme needs no tab of its own: back to where the user was.
					if (item && before?.isConnected) before.click();
				},
			});
		});
	};
	const listen = (event: Event): void => {
		const path = event.composedPath().filter(isElement);
		const end = path.findIndex((element) => held.has(element));
		if (end < 0) return;
		if (event.type === 'keydown') {
			const { key, ctrlKey, metaKey, altKey } = event as KeyboardEvent;
			// Leaving the control, and every shortcut, work as ever.
			if (ctrlKey || metaKey || altKey || key === 'Tab' || key === 'Escape') return;
			// The browser turns these two into the click that is answered below.
			if (key !== 'Enter' && key !== ' ') event.preventDefault();
		} else if (event.type !== 'pointerdown') {
			// Also keeps the focus, and with it a text being edited, where it is.
			event.preventDefault();
		}
		event.stopImmediatePropagation();
		if (event.type === 'click') press(path.slice(0, end + 1));
	};
	for (const type of EVENTS) root.addEventListener(type, listen, true);
	return () => {
		for (const type of EVENTS) root.removeEventListener(type, listen, true);
	};
}
