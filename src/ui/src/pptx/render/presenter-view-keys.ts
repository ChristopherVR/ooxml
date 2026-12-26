/**
 * What a key of the slide show changes in Presenter View. The show keeps its pointer tool and ink
 * with the stage; Presenter View has them in the snapshot that the audience window follows, so the
 * keys for them write there while it is up.
 *
 * @module render/presenter-view-keys
 */
import { isEditorTextInputTarget } from './editor-key-target';
import type { PresentationKeyAction } from './presentation-keymap';
import type { PresentationSnapshot } from './presentation-session-types';
import { eventOwnsSpaceKey } from './viewport-navigation';

const LIST = '[data-pptx-presenter-navigator]';
const CONSOLE = `[data-pptx-presenter-control], [data-pptx-presenter-notes], ${LIST}`;

/** What got the key before, and whether Tab had moved the focus there; a click may have. */
let last: { target: WeakRef<Element>; key: string; isTabbed: boolean } | undefined;

function isTabbedTo(target: Element, key: string): boolean {
	const isTabbed = last?.target.deref() === target ? last.isTabbed : last?.key === 'Tab';
	const isModifier = /^(?:Shift|Control|Alt|Meta)$/u.test(key);
	last = { target: new WeakRef(target), key: isModifier && last ? last.key : key, isTabbed };
	return isTabbed;
}

/**
 * Takes a key that is for a control of Presenter View and not for the show; call it first for every
 * key. Text that is typed in the notes stays there, Enter and Space press the button that Tab moved
 * to, and Escape closes the list of all slides before it ends the show. After a click on a button
 * they go on with the show, and so does every key while the focus is where the show was started.
 */
export function takePresenterControlKey(event: KeyboardEvent): boolean {
	const path = (event.composedPath?.() ?? []).filter((node) => node instanceof Element);
	const [target] = path;
	if (!target) return false;
	const isTabbed = isTabbedTo(target, event.key);
	const isInConsole = path.some((node) => node.matches(CONSOLE));
	if (isInConsole && event.defaultPrevented) return true;
	if (event.key === 'Escape') {
		// Its Close button is the first one.
		const close = target.ownerDocument.querySelector<HTMLElement>(`${LIST} button`);
		if (!close) return false;
		event.preventDefault();
		close.click();
		return true;
	}
	if (!isInConsole) return false;
	if (isEditorTextInputTarget(target)) return true;
	const isPress = event.key === 'Enter' || event.key === ' ';
	return isPress && isTabbed && eventOwnsSpaceKey(event);
}

/**
 * Gives the focus in `list` back to the viewer, before the list of all slides goes away with it: a
 * viewer that hears its keys on its own element would get none after that.
 */
export function leavePresenterList(list: Element | undefined): void {
	if (!list?.contains(list.ownerDocument.activeElement)) return;
	list.parentElement?.closest<HTMLElement>('[tabindex]')?.focus({ preventScroll: true });
}

/** The change to the snapshot; undefined for a key that does the same as in the show. */
export function presenterKeyPatch(
	key: PresentationKeyAction,
	snapshot: PresentationSnapshot,
	slideIndex: number,
): Partial<PresentationSnapshot> | undefined {
	switch (key.action) {
		case 'pointerTool':
			return {
				pointer: {
					...(snapshot.pointer ?? { x: 0.5, y: 0.5, color: '#ef4444' }),
					tool: key.tool === 'arrow' ? 'none' : key.tool,
				},
			};
		case 'eraseAnnotations':
			return {
				inkStrokes: (snapshot.inkStrokes ?? []).filter(
					(stroke) => stroke.slideIndex !== slideIndex,
				),
			};
		case 'toggleInkMarkup':
			return { inkMarkupVisible: snapshot.inkMarkupVisible === false };
		case 'toggleBlackScreen':
			return { blackout: snapshot.blackout === 'black' ? 'none' : 'black' };
		case 'toggleWhiteScreen':
			return { blackout: snapshot.blackout === 'white' ? 'none' : 'white' };
		default:
			return undefined;
	}
}
