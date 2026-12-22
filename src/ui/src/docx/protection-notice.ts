// Says why an edit did nothing when the document's protection refused it (a shortcut, the context
// menu or a dialog has no disabled button to show the reason on). Loaded at the first refusal.
import type { EditorView } from 'prosemirror-view';

/** Said of an inserted building block when something of it could not be brought along. */
export const PARTIAL_ENTRY =
	'Part of the building block was left out, such as a list, a linked picture, an object or a comment.';

const SHOWN_MS = 5000;
const STYLE =
	'position:absolute;z-index:40;inset-block-end:48px;inset-inline-start:50%;translate:-50%;' +
	'max-width:min(32rem,90%);padding:var(--office-space-2) var(--office-space-4);' +
	'border:var(--office-border-width,1px) solid var(--office-border);' +
	'border-radius:var(--office-radius-md);background:var(--office-popover,Canvas);' +
	'color:var(--office-foreground,CanvasText);box-shadow:var(--office-shadow-lg);' +
	'font:var(--office-font-size-sm,13px)/1.4 var(--office-font,system-ui);pointer-events:none';

/** A refusal this soon after the last one is a key held down, not another command. */
const REPEAT_MS = 700;

const shownNotices = new WeakMap<
	Element,
	{ timer: ReturnType<typeof setTimeout>; refused: number }
>();

/**
 * Shows `message` over the editor for a few seconds; screen readers announce it. A held
 * key only keeps it longer; another refused command replaces it, so it is announced again.
 */
export function showProtectionNotice(view: EditorView, message: string): void {
	if (view.isDestroyed) return;
	const root = view.dom.getRootNode() as Document | ShadowRoot;
	const frame = root.querySelector('.dve-frame') ?? view.dom.parentElement;
	if (!frame) return;
	let notice = frame.querySelector<HTMLElement>(':scope > .dve-protection-notice');
	const last = notice && shownNotices.get(notice);
	if (last) clearTimeout(last.timer);
	const refused = Date.now();
	if (!notice || !last || notice.textContent !== message || refused - last.refused > REPEAT_MS) {
		notice?.remove();
		notice = view.dom.ownerDocument.createElement('div');
		notice.className = 'dve-protection-notice';
		notice.setAttribute('role', 'alert');
		notice.style.cssText = STYLE;
		frame.append(notice);
		notice.textContent = message;
	}
	const shown = notice;
	shownNotices.set(shown, { refused, timer: setTimeout(() => shown.remove(), SHOWN_MS) });
}
