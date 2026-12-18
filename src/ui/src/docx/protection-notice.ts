// Says why an edit did nothing when the document's protection refused it (a shortcut, the context
// menu or a dialog has no disabled button to show the reason on). Loaded at the first refusal.
import type { EditorView } from 'prosemirror-view';

const SHOWN_MS = 5000;
const STYLE =
	'position:absolute;z-index:40;inset-block-end:48px;inset-inline-start:50%;translate:-50%;' +
	'max-width:min(32rem,90%);padding:var(--office-space-2) var(--office-space-4);' +
	'border:var(--office-border-width,1px) solid var(--office-border);' +
	'border-radius:var(--office-radius-md);background:var(--office-popover,Canvas);' +
	'color:var(--office-foreground,CanvasText);box-shadow:var(--office-shadow-lg);' +
	'font:var(--office-font-size-sm,13px)/1.4 var(--office-font,system-ui);pointer-events:none';

const timers = new WeakMap<Element, ReturnType<typeof setTimeout>>();

/** Shows `message` over the editor for a few seconds; screen readers announce it. */
export function showProtectionNotice(view: EditorView, message: string): void {
	if (view.isDestroyed) return;
	const root = view.dom.getRootNode() as Document | ShadowRoot;
	const frame = root.querySelector('.dve-frame') ?? view.dom.parentElement;
	if (!frame) return;
	const shown = frame.querySelector(':scope > .dve-protection-notice');
	if (shown) {
		clearTimeout(timers.get(shown));
		shown.remove();
	}
	const notice = view.dom.ownerDocument.createElement('div');
	notice.className = 'dve-protection-notice';
	notice.setAttribute('role', 'alert');
	notice.style.cssText = STYLE;
	notice.textContent = message;
	frame.append(notice);
	timers.set(
		notice,
		setTimeout(() => notice.remove(), SHOWN_MS),
	);
}
