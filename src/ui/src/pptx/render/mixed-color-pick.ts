/**
 * A pick in a colour box that stands for several elements of different colours (`data-mixed`, see
 * `inspector/mixed-control`). The box is crossed out, but its native input still holds the first
 * element's colour, and a browser reports no pick of the colour an input holds already: that one
 * colour could not be given to the others. The input is moved one shade away while its picker is
 * open, which the crossed-out box does not show, and put back when nothing was picked.
 *
 * It also tells the shared colour controller that the pick began mixed: the first shade gives the
 * elements one colour, so the box is no longer mixed when the pick settles.
 *
 * @module render/mixed-color-pick
 */

interface MixedPick {
	readonly input: HTMLInputElement;
	/** The colour the input held, and the one its picker opened on. */
	readonly held: string;
	readonly opened: string;
	/** `change` was seen: a later shade is a new pick. */
	settled: boolean;
	/** A shade was picked, so the input's colour is the user's. */
	picked: boolean;
}

let pick: MixedPick | undefined;
const watched = new WeakSet<Document>();

/** `#rrggbb` one step of blue away; undefined for any other value. */
function nextShade(hex: string): string | undefined {
	if (!/^#[\da-f]{6}$/iu.test(hex)) {
		return undefined;
	}
	const value = Number.parseInt(hex.slice(1), 16) ^ 1;
	return `#${value.toString(16).padStart(6, '0')}`;
}

/** The colour input an event comes from, inside a shadow root too. */
function colorInputOf(event: Event): HTMLInputElement | undefined {
	const [target] = event.composedPath() as Partial<HTMLInputElement>[];
	return target?.localName === 'input' && target.type === 'color'
		? (target as HTMLInputElement)
		: undefined;
}

function begin(input: HTMLInputElement, opens: boolean): MixedPick | undefined {
	if (!input.hasAttribute('data-mixed') || input.disabled) {
		return undefined;
	}
	const held = input.value;
	const opened = opens ? (nextShade(held) ?? held) : held;
	if (opened !== held) {
		input.value = opened;
	}
	return { input, held, opened, settled: false, picked: !opens };
}

function onClick(event: Event): void {
	const input = colorInputOf(event);
	if (input) {
		putBack();
		pick = begin(input, true);
	}
}

/** `input` and `change`, before the binding's own listener hears them. */
function onPick(event: Event): void {
	const input = colorInputOf(event);
	if (!input) {
		return;
	}
	if (pick?.input !== input || (pick.settled && event.type === 'input')) {
		pick = begin(input, false);
	}
	if (pick) {
		pick.picked = true;
		pick.settled = event.type === 'change';
	}
}

/** Give the input its colour back, unless a pick or the binding has changed it since. */
function putBack(): void {
	if (pick && !pick.picked && pick.input.value === pick.opened) {
		pick.input.value = pick.held;
	}
}

function onBlur(event: Event): void {
	// A picker in a window of its own takes the focus from the whole page.
	if (pick && colorInputOf(event) === pick.input && pick.input.ownerDocument.hasFocus()) {
		putBack();
		pick = undefined;
	}
}

/** Watch the colour boxes of the page, once, whoever asks; nothing on a server. */
export function watchMixedColorPicks(): void {
	const doc = typeof document === 'undefined' ? undefined : document;
	if (!doc || watched.has(doc)) {
		return;
	}
	watched.add(doc);
	doc.addEventListener('click', onClick, true);
	doc.addEventListener('input', onPick, true);
	doc.addEventListener('change', onPick, true);
	doc.addEventListener('blur', onBlur, true);
}

/** Whether the pick now reported began in a box that stood for several colours. */
export const isMixedColorPick = (): boolean => pick?.input.isConnected === true;
