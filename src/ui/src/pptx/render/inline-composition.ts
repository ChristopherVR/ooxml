/**
 * What waits for an IME composition in an inline text editor: redrawing or restyling the runs under
 * one would cut the word short. Both kinds of editor, the plain and the list one, follow theirs here.
 *
 * @module render/inline-composition
 */
import { INLINE_EDITOR_SELECTOR } from './context-menu-target';

export interface InlineComposition {
	readonly active: boolean;
	/** Run `task` once the characters of the composition are in the text. */
	after(task: () => void): void;
}

const compositions = new WeakMap<HTMLElement, InlineComposition>();

/** Follow the compositions in `root`, the editable element or one around it. Once per element. */
export function followComposition(root: HTMLElement): InlineComposition {
	const known = compositions.get(root);
	if (known) {
		return known;
	}
	let active = false;
	const waiting: (() => void)[] = [];
	const composition: InlineComposition = {
		get active() {
			return active;
		},
		after: (task) => {
			waiting.push(task);
		},
	};
	root.addEventListener('compositionstart', () => {
		active = true;
	});
	root.addEventListener('compositionend', () => {
		active = false;
		// After the `input` event that follows, so the final characters are in the text.
		setTimeout(() => {
			for (const task of active ? [] : waiting.splice(0)) {
				task();
			}
		});
	});
	compositions.set(root, composition);
	return composition;
}

/**
 * Hold `run`, a format for the element `target` names, back while the open editor has an IME
 * composition. True when it was held. It runs once the composition has ended, and is dropped when
 * that editor has closed or `target` names another element by then: callers read the selection and
 * the text again, and their patch may carry the runs of the text it was made for.
 */
export function deferWhileComposing(
	target: () => string | null | undefined,
	run: () => void,
): boolean {
	const surface =
		typeof document === 'undefined'
			? null
			: document.querySelector<HTMLElement>(INLINE_EDITOR_SELECTOR);
	// A list editor is the surface itself or, in some bindings, the element inside it.
	const inner = surface?.firstElementChild as HTMLElement | null | undefined;
	const composition = [surface, inner]
		.map((root) => root && compositions.get(root))
		.find((found) => found?.active);
	if (!surface || !composition) {
		return false;
	}
	const id = target();
	composition.after(() => {
		if (id && surface.isConnected && target() === id) {
			run();
		}
	});
	return true;
}
