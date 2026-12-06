/**
 * Classify the element a key press came from, for {@link ./editor-keymap}.
 *
 * Split out of `editor-keymap.ts` (file-size limit) and kept together because
 * both predicates answer the same question for every binding: "is this key
 * press aimed at the editor, or at some other control that owns it?"
 *
 * @module render/editor-key-target
 */

const FORM_FIELD_TAGS = /^(?:INPUT|TEXTAREA|SELECT)$/u;

/** Minimal element shape the predicates read; `unknown` targets are narrowed to it. */
interface KeyTargetElement {
	tagName?: string;
	isContentEditable?: boolean;
	closest?: (selector: string) => unknown;
	shadowRoot?: { activeElement?: unknown } | null;
}

function asElement(target: unknown): (KeyTargetElement & { tagName: string }) | null {
	const element = target as KeyTargetElement | null;
	if (!element || typeof element.tagName !== 'string') {
		return null;
	}
	return element as KeyTargetElement & { tagName: string };
}

/**
 * The element a key press really came from. A custom element with a shadow root
 * (the SmartArt text pane) retargets the event to its host, so
 * a field inside it looks like the host; follow the focused element down through
 * open shadow roots to the real field.
 */
function deepTarget(target: unknown): unknown {
	let current = target as KeyTargetElement | null;
	for (let depth = 0; depth < 8; depth++) {
		const inner = current?.shadowRoot?.activeElement as KeyTargetElement | null | undefined;
		if (!inner || typeof inner.tagName !== 'string') {
			break;
		}
		current = inner;
	}
	return current;
}

/**
 * True when a key press is the user typing into a field rather than driving the
 * editor. Kept here so every binding classifies the same targets: a binding that
 * forgot `<select>` would swallow the arrow keys of its own dropdowns.
 */
export function isEditorTextInputTarget(target: unknown): boolean {
	const element = asElement(deepTarget(target));
	if (!element) {
		return false;
	}
	return FORM_FIELD_TAGS.test(element.tagName) || element.isContentEditable === true;
}

/** Bare keys a focused control (a menu, list, tab row, toolbar or slider) moves through itself. */
const CONTROL_KEYS =
	/^(?:Arrow(?:Up|Down|Left|Right)|Page(?:Up|Down)|Home|End| |Enter|Delete|Backspace)$/u;

/** Roles whose element handles the bare navigation keys itself. */
const CONTROL_ROLES = new Set([
	'menu',
	'menubar',
	'menuitem',
	'menuitemcheckbox',
	'menuitemradio',
	'listbox',
	'option',
	'tablist',
	'tab',
	'toolbar',
	'combobox',
	'slider',
	'spinbutton',
	'radiogroup',
	'radio',
	'grid',
	'tree',
	'treeitem',
]);

/** The event fields {@link isKeyOwnedByControl} reads (a DOM `KeyboardEvent` satisfies it). */
export interface ControlKeyEvent {
	key: string;
	ctrlKey?: boolean;
	metaKey?: boolean;
	altKey?: boolean;
	defaultPrevented?: boolean;
	target?: EventTarget | null;
	composedPath?: () => EventTarget[];
}

/**
 * Roles that only move between their items on the arrows: Delete and Backspace pressed on a
 * ribbon button (inside the tab row or toolbar) still delete the selection, as in PowerPoint,
 * where a clicked ribbon command leaves the keyboard with the slide.
 */
const NAVIGATION_ONLY_ROLES = new Set(['toolbar', 'tablist', 'tab', 'menubar']);
const DELETE_KEYS = /^(?:Delete|Backspace)$/u;

function hasControlRole(node: unknown, key: string): boolean {
	const element = node as { getAttribute?: (name: string) => string | null } | null;
	const role = typeof element?.getAttribute === 'function' ? element.getAttribute('role') : null;
	if (role === null || !CONTROL_ROLES.has(role)) {
		return false;
	}
	return !(DELETE_KEYS.test(key) && NAVIGATION_ONLY_ROLES.has(role));
}

/**
 * True when a bare navigation key (an arrow, a Page key, Home, End, Space, Enter, Delete or
 * Backspace, or Escape once claimed) belongs to the control it was pressed in rather than to the
 * editor: a context menu, a drop-down list, the ribbon's tab row or toolbar. Either the control
 * already claimed it (`preventDefault`), or the key came from inside an element whose role moves
 * through its own items. Every binding checks this before paging slides, nudging or deleting, so
 * ArrowDown in a slide's context menu moves the menu and not the deck. Chords (Ctrl, Cmd, Alt)
 * are never owned: Ctrl+Z still undoes from the ribbon, as in PowerPoint.
 */
export function isKeyOwnedByControl(event: ControlKeyEvent): boolean {
	if (event.ctrlKey || event.metaKey || event.altKey) {
		return false;
	}
	const navigation = CONTROL_KEYS.test(event.key);
	if (event.defaultPrevented === true) {
		return navigation || event.key === 'Escape';
	}
	if (!navigation) {
		return false;
	}
	const path = event.composedPath?.() ?? [];
	if (path.length > 0) {
		return path.some((node) => hasControlRole(node, event.key));
	}
	let node = event.target as { getAttribute?: unknown; parentElement?: unknown } | null;
	for (let depth = 0; node && depth < 64; depth++) {
		if (hasControlRole(node, event.key)) {
			return true;
		}
		node = node.parentElement as typeof node;
	}
	return false;
}
