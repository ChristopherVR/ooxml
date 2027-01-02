/**
 * The ribbon's deck-wide buttons while the rest of a long deck parses. They stay on the ribbon,
 * greyed: one that is a whole command (a theme, Header & Footer) is run once the deck is whole
 * (`ProgressiveDeckController.ask`), and says so to a screen reader. Any other is announced as
 * disabled, and a press answers that it is not available yet.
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

/** How long a picked theme may take to reach the slides. What waits behind it then goes on. */
const EDIT_MS = 5_000;

const BUTTONS = 'button, [role="button"], [role="option"]';

const isElement = (target: EventTarget): target is HTMLElement =>
	(target as Partial<Node>).nodeType === 1;

/** The command `button` stands for, when it is one that waits for the deck and then runs. */
function waitingCommand(button: HTMLElement, path: readonly HTMLElement[]) {
	const id = path
		.map((element) => element.dataset['ribbonControl'])
		.find((control) => control !== undefined && (GALLERIES.has(control) || OPENERS.has(control)));
	const item = button.dataset['galleryItem'];
	return !id || button.hasAttribute('aria-haspopup') || (GALLERIES.has(id) && !item)
		? undefined
		: { id, item };
}

/** What a held button was before it was marked, and what it was marked with. */
interface Mark {
	name: 'aria-disabled' | 'aria-description';
	before: string | null;
	value: string;
}

/**
 * Tell assistive technology about the buttons in the held controls: those that only answer that
 * they are not available yet are disabled, and the others say that they wait (`waits`; without it
 * nothing can wait, and all are disabled). `marks` keeps what was marked, for
 * {@link unmarkDeckCommands}.
 */
export function markDeckCommands(
	held: Iterable<HTMLElement>,
	marks: Map<HTMLElement, Mark>,
	waits: string | undefined,
): void {
	const mark = (element: HTMLElement, above: readonly HTMLElement[]): void => {
		const button = element.matches(BUTTONS);
		if (!button && !element.shadowRoot) return;
		const path = [element];
		for (let parent = element.parentElement; parent; parent = parent.parentElement) {
			path.push(parent);
		}
		path.push(...above);
		if (element.shadowRoot) markAll(element.shadowRoot, path);
		if (!button || marks.has(element) || element.matches(':disabled, [aria-disabled="true"]')) {
			return;
		}
		const [name, value] =
			waits !== undefined && waitingCommand(element, path)
				? (['aria-description', waits] as const)
				: (['aria-disabled', 'true'] as const);
		marks.set(element, { name, before: element.getAttribute(name), value });
		element.setAttribute(name, value);
	};
	const markAll = (root: ParentNode, above: readonly HTMLElement[]): void => {
		for (const element of root.querySelectorAll<HTMLElement>('*')) mark(element, above);
	};
	for (const element of marks.keys()) {
		if (!element.isConnected) marks.delete(element);
	}
	for (const element of held) {
		if (!element.isConnected) continue;
		// A held control, such as Header & Footer, can be the button itself.
		mark(element, []);
		markAll(element, []);
	}
}

/** Take the marks away again, except where the binding has written its own value since. */
export function unmarkDeckCommands(marks: Map<HTMLElement, Mark>): void {
	for (const [element, { name, before, value }] of marks) {
		if (element.getAttribute(name) !== value) continue;
		if (before === null) element.removeAttribute(name);
		else element.setAttribute(name, before);
	}
	marks.clear();
}

/**
 * Answer for the controls in `held` until the returned function is called. `unavailable` tells the
 * user that a control has to wait for the deck.
 */
export function holdDeckCommands(
	root: HTMLElement,
	held: ReadonlyMap<HTMLElement, string>,
	controller: ProgressiveDeckController,
	unavailable: () => void,
	/** The buttons disabled here and not by the editor (`markDeckCommands`). */
	marks: ReadonlyMap<HTMLElement, unknown> = new Map(),
): () => void {
	const press = (path: readonly HTMLElement[]): void => {
		const button = path.find((element) => element.matches(BUTTONS));
		if (!button || button.matches(':disabled')) return;
		if (button.matches('[aria-disabled="true"]') && !marks.has(button)) return;
		const command = waitingCommand(button, path);
		if (!command) {
			unavailable();
			return;
		}
		const { id, item } = command;
		const label = (button.getAttribute('aria-label') ?? button.textContent ?? '').trim();
		controller.ask(
			item ? id : 'open',
			label.slice(0, 80),
			(signal) =>
				new Promise<boolean>((resolve) => {
					const edited = controller.nextEdit();
					const before = ribbonTabButtons(root).find(
						(tab) => tab.getAttribute('aria-selected') === 'true',
					);
					signal?.addEventListener('abort', () => resolve(false), { once: true });
					runRibbonControl(root, RIBBON_SEARCH_COMMAND_PREFIX + id, {
						item,
						signal,
						pressed: (found) => {
							// A picked theme needs no tab of its own: back to where the user was.
							if (item && before?.isConnected) before.click();
							// A dialog is open now and holds nothing back. A theme ends when the slides have it.
							if (!found || !item) resolve(found);
							else {
								setTimeout(() => resolve(true), EDIT_MS);
								void edited.then(() => resolve(true));
							}
						},
					});
				}),
		);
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
