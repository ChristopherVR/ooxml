/**
 * The field rows of the side pane, named for the cards look.
 *
 * Five bindings write a caption and its controls with their own elements and classes: a caption
 * beside its field, above it, as a bare text node, or two pairs in one element. Rather than
 * matching each binding's classes, the chrome observer (`chrome-state.ts`) reads the structure
 * they share, some text followed by controls, and writes one attribute per row, one per part and
 * one on what holds them. The default look reads none of them.
 */

/**
 * On a row: `field` (a caption and its controls), `check` (a check box and its text), `palette`
 * (theme colours under a caption) or `block` (a text area or gallery under its caption).
 */
export const FIELD_ROW_ATTRIBUTE = 'data-pptx-field-row';
/** On every element between a row and its pane. */
export const FIELD_ROWS_ATTRIBUTE = 'data-pptx-field-rows';
/**
 * On a part of a row: `caption`, `control` (what follows a caption), `more` (a second field, a
 * unit, a button) or `line` (a palette or note that takes a line of its own).
 */
export const FIELD_PART_ATTRIBUTE = 'data-pptx-field';

const CHECK = 'pptx-ui-checkbox, input[type="checkbox"], input[type="radio"]';
/** The controls that make a row; text areas and file inputs keep the full width of the pane. */
const FIELD =
	'input:not([type="checkbox"], [type="radio"], [type="file"], [type="hidden"]), select, pptx-ui-select';
const CONTROL = `${FIELD}, ${CHECK}, button, textarea, input[type="file"]`;
const PALETTE = 'pptx-ui-color-grid';
const HEADING =
	'h1, h2, h3, h4, h5, h6, legend, summary, .pptx-editor-heading, [data-pptx-chrome="inspector-heading"]';
/** Subtrees with a layout of their own: tables, and grids of cells built from other elements. */
const OPAQUE = `${CONTROL}, ${PALETTE}, svg, table, [role="grid"], .pptxv-table-grid`;
/** A text this short after a control is its unit or readout (`px`, `100%`). */
const UNIT_LENGTH = 6;

type SetAttribute = (element: Element, name: string, value: string) => void;

const textOf = (node: Node): string => node.textContent?.trim() ?? '';

/** Whether `element` is one of `selector`, or wraps one (`<span><input> 100%</span>`). */
const holds = (element: Element | null, selector: string): boolean =>
	element !== null && (element.matches(selector) || element.querySelector(selector) !== null);

/** The parts of `element` when it is a caption with fields after it, else null. */
function readFieldRow(element: Element): Map<Element, string> | null {
	const parts = new Map<Element, string>();
	let caption = false;
	let controlNext = false;
	let fields = 0;
	for (const node of element.childNodes) {
		if (node.nodeType === 3) {
			if (textOf(node) === '') continue;
			// A bare text can be the first caption only: it takes the first cell by itself.
			if (caption) return null;
			caption = controlNext = true;
			continue;
		}
		if (node.nodeType !== 1) continue;
		const child = node as Element;
		if (child.matches(HEADING)) return null;
		if (holds(child, FIELD)) {
			if (!caption) return null;
			fields++;
			parts.set(child, controlNext ? 'control' : 'more');
			controlNext = false;
		} else if (holds(child, CHECK) || holds(child, PALETTE)) {
			parts.set(child, 'line');
		} else if (holds(child, CONTROL)) {
			parts.set(child, child.matches('button') && fields > 0 ? 'more' : 'line');
		} else if (textOf(child) !== '') {
			if (fields === 0 && controlNext) return null;
			const captions = fields === 0 || holds(child.nextElementSibling, FIELD);
			const unit = !child.matches('label') && textOf(child).length <= UNIT_LENGTH;
			if (fields > 0 && unit) parts.set(child, 'more');
			else {
				parts.set(child, captions ? 'caption' : 'line');
				caption = true;
				controlNext = captions;
			}
		}
	}
	return caption && fields > 0 ? parts : null;
}

/** The kind of a row that has no field, or null when `element` is not one. */
function readPlainRow(element: Element): 'block' | 'check' | 'palette' | null {
	if (textOf(element) === '' || element.querySelector(HEADING)) return null;
	const label = element.matches('label') && !element.querySelector(FIELD);
	if (label && element.querySelectorAll(CHECK).length === 1) return 'check';
	if (label && element.querySelector('textarea')) return 'block';
	if (label) return null;
	if (element.matches('[role="group"]')) {
		const first = element.firstElementChild;
		return first && textOf(first) !== '' && !holds(first, CONTROL) ? 'block' : null;
	}
	const [caption, palette] = element.children;
	if (element.children.length !== 2 || !caption?.matches('label, span') || !palette) return null;
	return holds(palette, PALETTE) && !palette.querySelector(CONTROL) ? 'palette' : null;
}

/** Name every row under `pane`; whether one of them has a field or a palette. */
function nameRows(pane: Element, set: SetAttribute): { rows: boolean; fields: boolean } {
	const found = { rows: false, fields: false };
	for (const child of pane.children) {
		if (child.matches(OPAQUE)) continue;
		const inside = nameRows(child, set);
		// What holds a field row is not one itself; a row may hold a check box and its text.
		const parts = inside.fields ? null : readFieldRow(child);
		const kind = parts ? 'field' : inside.rows ? null : readPlainRow(child);
		if (kind) set(child, FIELD_ROW_ATTRIBUTE, kind);
		else if (inside.rows) set(child, FIELD_ROWS_ATTRIBUTE, 'true');
		for (const [part, name] of parts ?? []) set(part, FIELD_PART_ATTRIBUTE, name);
		found.rows ||= inside.rows || kind !== null;
		found.fields ||= inside.fields || (kind !== null && kind !== 'check');
	}
	return found;
}

/** Name the rows of the side pane `pane`, their parts and what holds them. */
export function nameFieldRows(pane: Element, set: SetAttribute): void {
	nameRows(pane, set);
}
