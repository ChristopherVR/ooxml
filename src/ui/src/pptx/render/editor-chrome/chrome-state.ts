/**
 * Structural state of the editor chrome, written as attributes so the shared sheet needs no
 * `:has()`.
 *
 * The bindings wrap the task panes, the inspector and the stage in different elements, and the
 * sheet used `:has()` to find those wrappers. Chrome re-matches a `:has()` rule on every DOM
 * change below the element it is anchored on, and the slide stage lives below the chrome body,
 * so each slide switch restyled the whole editor about ten times. One observer per editor now
 * names the wrappers instead (`data-pptx-body-slot`, `data-pptx-task-pane` and friends) and the
 * sheet selects on those attributes, which a DOM change below them does not invalidate.
 *
 * It also names the side pane's field rows (`field-rows.ts`), which each binding writes its own way.
 *
 * Every binding mounts the observer next to its copy of the chrome sheet (`EditorChromeStyle`).
 */

import { nameFieldRows } from './field-rows';

const EDITOR = '[data-pptx-editor-chrome]';
const BODY = '[data-pptx-chrome="body"]';
const COMMENTS = '[data-pptx-comments-panel]';
const SELECTION = '[data-pptx-selection-pane]';
const ADD_IN = 'office-ui-add-in-pane';
const DESIGNER = 'pptx-ui-designer-pane';
const PANE_CONTENT = `${COMMENTS}, ${SELECTION}, ${ADD_IN}, ${DESIGNER}`;
const INSPECTOR = '[data-pptx-inspector], [data-pptx-chrome="inspector"]';
const CHROME_INSPECTOR = '[data-pptx-chrome="inspector"]';
const VIEWPORT = '[data-pptx-viewport]';
const NOTES = '[data-pptx-chrome="notes"]';
const STATUS_BAR = 'pptx-ui-status-bar';
const RIBBON = '[data-pptx-chrome="ribbon"]';
const RIBBON_CONTENT = '[data-pptx-chrome="ribbon-content"]';
const MANIFEST_TAB = 'pptx-ui-ribbon-tabs[data-manifest-tab-active]';
const HOME_FONT = '[data-ribbon-group="home.font"]';
const ARRANGE_CONTROLS = '[data-pptx-chrome="arrange-controls"]';
/** The contextual tabs whose Arrange group holds the binding's arrange controls. */
export const COMPACT_ARRANGE_GROUPS = [
	'shapeFormat',
	'pictureFormat',
	'videoFormat',
	'audioFormat',
	'smartArtFormat',
]
	.map((tab) => `[data-ribbon-group="${tab}.arrange"]`)
	.join(', ');

/** On each direct child of the chrome body: what it is or holds (space-separated tokens). */
export const BODY_SLOT_ATTRIBUTE = 'data-pptx-body-slot';
/** On the chrome body: which task panes it holds (`open`, `selection`, `add-in`, `designer`). */
export const TASK_PANE_ATTRIBUTE = 'data-pptx-task-pane';
/** On an element inside the body whose direct child is the slide viewport. */
export const VIEWPORT_HOST_ATTRIBUTE = 'data-pptx-viewport-host';
/** On the notes, or the body without notes, when no status bar follows (a host can hide it). */
export const LAST_REGION_ATTRIBUTE = 'data-pptx-last-region';
/** On the ribbon while an add-in's own tab is selected. */
export const MANIFEST_TAB_ATTRIBUTE = 'data-pptx-manifest-tab-active';
/** On a ribbon content row that holds the Home tab's Font group. */
export const HOME_RIBBON_ATTRIBUTE = 'data-pptx-ribbon-home';
/** On the `div` that directly wraps a binding's arrange controls. */
export const ARRANGE_HOST_ATTRIBUTE = 'data-pptx-arrange-host';
/**
 * On a contextual Arrange group: its small commands stack three to a column (the shared ribbon
 * group's `data-stack-small`). Every binding nests the controls differently, so the attribute
 * goes on the group, whose row is the one grid all of them flatten into.
 */
export const STACK_SMALL_ATTRIBUTE = 'data-stack-small';

/** Attributes whose change can move an element in or out of a slot. */
const WATCHED_ATTRIBUTES = [
	'data-pptx-comments-panel',
	'data-pptx-selection-pane',
	'data-pptx-inspector',
	'data-pptx-chrome',
	'data-pptx-viewport',
	'data-ribbon-group',
	'data-manifest-tab-active',
	'role',
];

/**
 * Writes an attribute only where its value changes, and takes it off every element that held it
 * on the previous pass and no longer qualifies.
 */
class AttributeWriter {
	#held = new Map<string, Set<Element>>();
	#next = new Map<string, Set<Element>>();

	set(element: Element, name: string, value: string): void {
		if (!value) return;
		if (element.getAttribute(name) !== value) element.setAttribute(name, value);
		let next = this.#next.get(name);
		if (!next) this.#next.set(name, (next = new Set()));
		next.add(element);
	}

	commit(): void {
		for (const [name, held] of this.#held) {
			const next = this.#next.get(name);
			for (const element of held) if (!next?.has(element)) element.removeAttribute(name);
		}
		this.#held = this.#next;
		this.#next = new Map();
	}
}

/** The direct child of `body` that holds `node`. */
function slotOf(body: Element, node: Element): Element | null {
	let slot: Element | null = node;
	while (slot && slot.parentElement !== body) slot = slot.parentElement;
	return slot;
}

function hasChild(parent: Element, selector: string): boolean {
	for (const child of parent.children) if (child.matches(selector)) return true;
	return false;
}

/** The task pane tokens of `body` and the slot tokens of each of its direct children. */
function syncBody(body: Element, writer: AttributeWriter): void {
	const slots = new Map<Element, Set<string>>();
	const add = (slot: Element, token: string): void => {
		let tokens = slots.get(slot);
		if (!tokens) slots.set(slot, (tokens = new Set()));
		tokens.add(token);
	};
	const pane = new Set<string>();
	// One walk of the body finds every pane, however deep a binding nests it.
	for (const content of body.querySelectorAll(PANE_CONTENT)) {
		const selection = content.matches(SELECTION);
		pane.add('open');
		if (selection) pane.add('selection');
		const slot = slotOf(body, content);
		if (!slot) continue;
		add(slot, 'pane');
		if (content.matches(COMMENTS)) add(slot, 'comments');
		if (selection) add(slot, 'selection');
	}
	if (hasChild(body, ADD_IN)) pane.add('add-in');
	if (hasChild(body, DESIGNER)) pane.add('designer');
	writer.set(body, TASK_PANE_ATTRIBUTE, [...pane].join(' '));
	for (const child of body.children) {
		if (child.matches(INSPECTOR) || hasChild(child, INSPECTOR)) add(child, 'inspector');
		if (hasChild(child, CHROME_INSPECTOR)) add(child, 'inspector-host');
		if (
			child.getAttribute('role') === 'separator' &&
			child.nextElementSibling?.matches(INSPECTOR) === true
		) {
			add(child, 'inspector-separator');
		}
	}
	for (const [slot, tokens] of slots) writer.set(slot, BODY_SLOT_ATTRIBUTE, [...tokens].join(' '));
	for (const viewport of body.querySelectorAll(VIEWPORT)) {
		const host = viewport.parentElement;
		if (host && host !== body) writer.set(host, VIEWPORT_HOST_ATTRIBUTE, 'true');
	}
}

/** Recompute every chrome state attribute under `root`. */
function syncEditorChromeState(root: Element, writer: AttributeWriter): void {
	for (const body of root.querySelectorAll(BODY)) syncBody(body, writer);
	if (!root.querySelector(STATUS_BAR)) {
		const last = root.querySelector(NOTES) ?? root.querySelector(BODY);
		if (last) writer.set(last, LAST_REGION_ATTRIBUTE, 'true');
	}
	for (const inspector of root.querySelectorAll(CHROME_INSPECTOR)) {
		nameFieldRows(inspector, (element, name, value) => writer.set(element, name, value));
	}
	for (const ribbon of root.querySelectorAll(RIBBON)) {
		if (ribbon.querySelector(MANIFEST_TAB)) writer.set(ribbon, MANIFEST_TAB_ATTRIBUTE, 'true');
	}
	for (const content of root.querySelectorAll(RIBBON_CONTENT)) {
		if (content.querySelector(HOME_FONT)) writer.set(content, HOME_RIBBON_ATTRIBUTE, 'true');
	}
	for (const group of root.querySelectorAll(COMPACT_ARRANGE_GROUPS)) {
		writer.set(group, STACK_SMALL_ATTRIBUTE, 'true');
	}
	for (const controls of root.querySelectorAll(ARRANGE_CONTROLS)) {
		const host = controls.parentElement;
		if (host?.localName === 'div') writer.set(host, ARRANGE_HOST_ATTRIBUTE, 'true');
	}
	writer.commit();
}

/** A change inside the slide stage, which changes on every switch and edit and holds no slot. */
function insideStage({ target, attributeName }: MutationRecord): boolean {
	if (attributeName === 'data-pptx-viewport') return false;
	const element = target.nodeType === 1 ? (target as Element) : target.parentElement;
	return element?.closest(VIEWPORT) != null;
}

/**
 * Keep the chrome state attributes of the editor around `anchor` (the binding's chrome style
 * element, or the editor root itself) current until the returned function is called.
 *
 * Attributes are written in a mutation observer callback, which runs before the next style
 * recalc, so a pane that opens never paints a frame with the old layout.
 */
export function observeEditorChromeState(anchor: Element): () => void {
	const root = anchor.closest(EDITOR);
	const View = anchor.ownerDocument.defaultView?.MutationObserver;
	if (!root || !View) return () => {};
	const writer = new AttributeWriter();
	syncEditorChromeState(root, writer);
	const observer = new View((records) => {
		if (!records.every(insideStage)) syncEditorChromeState(root, writer);
	});
	observer.observe(root, {
		childList: true,
		subtree: true,
		attributes: true,
		attributeFilter: WATCHED_ATTRIBUTES,
	});
	return () => {
		observer.disconnect();
		writer.commit();
	};
}
