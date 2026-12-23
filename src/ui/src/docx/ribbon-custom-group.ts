/**
 * The groups a user makes with Customize Ribbon. A command keeps its one button where Word has it;
 * a group of the user's shows a button that presses it and follows its state. That button carries
 * no `aria-label` of its own, since the editor finds a command by the label of its first button.
 */
import { inHostHiddenTab } from '../embedding/host-ribbon-tabs';
import { ribbonControlId } from './ribbon-visibility';

/** A button that acts at once. One that opens a menu places it at the button, so it cannot move. */
export const isPlainCommand = (control: HTMLElement): boolean =>
	control instanceof HTMLButtonElement && !control.hasAttribute('aria-haspopup');

/** What the button shows of the command's state. */
const STATE = [
	'disabled',
	'aria-disabled',
	'aria-pressed',
	'title',
	'data-unavailable',
	// A command the user or the host took away is gone here too.
	'data-dve-hidden',
];

/** The observers of a group's buttons, let go when the group is drawn again. */
const watched = new WeakMap<HTMLElement, MutationObserver>();

function mirror(source: HTMLButtonElement): HTMLButtonElement {
	const button = source.ownerDocument.createElement('button');
	button.type = 'button';
	button.className = 'ribbon-large ribbon-custom-command';
	// Its KeyTip follows the command's English name, as the KeyTip of the command itself does.
	button.dataset.keytipName =
		source.dataset.localearialabel ?? source.getAttribute('aria-label') ?? '';
	const icon = source.querySelector('svg')?.cloneNode(true);
	const caption = source.ownerDocument.createElement('span');
	caption.textContent = source.getAttribute('aria-label');
	button.append(...(icon ? [icon] : []), caption);
	// Pressing it must not take the focus, and the selection, from the document.
	button.addEventListener('mousedown', (event) => event.preventDefault());
	button.addEventListener('click', () => source.click());
	return button;
}

function syncState(source: HTMLElement, button: HTMLElement): void {
	for (const name of STATE) {
		const value = source.getAttribute(name);
		if (value === null) button.removeAttribute(name);
		else button.setAttribute(name, value);
	}
}

/** Draws the buttons of `ids`; a command this editor or its host does not have is left out. */
export function fillCustomGroup(
	toolbar: HTMLElement,
	group: HTMLElement,
	ids: readonly string[],
): void {
	const sources = new Map<string, HTMLButtonElement>();
	for (const control of toolbar.querySelectorAll<HTMLButtonElement>('button[aria-label]')) {
		const id = ribbonControlId(control);
		if (id && !sources.has(id) && isPlainCommand(control) && !inHostHiddenTab(control))
			sources.set(id, control);
	}
	const present = ids.filter((id) => sources.has(id));
	const drawn = JSON.stringify(present.map((id) => sources.get(id)?.getAttribute('aria-label')));
	// Drawn already: a redraw would take the focus from the button that has it.
	if (group.dataset.drawn === drawn) return;
	group.dataset.drawn = drawn;
	const buttons = new Map<Node, HTMLButtonElement>();
	for (const id of present) {
		const source = sources.get(id);
		if (source) buttons.set(source, mirror(source));
	}
	group.replaceChildren(...buttons.values());
	for (const [source, button] of buttons) syncState(source as HTMLElement, button);
	watched.get(group)?.disconnect();
	const observer = new MutationObserver((records) => {
		for (const { target } of records) {
			const button = buttons.get(target);
			if (button) syncState(target as HTMLElement, button);
		}
	});
	for (const source of buttons.keys())
		observer.observe(source, { attributes: true, attributeFilter: STATE });
	watched.set(group, observer);
}
