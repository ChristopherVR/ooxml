import type { VisioTextFormatEdit } from './edit-formatting-commands';
import { assertFormattingText, formattingRows } from './edit-formatting-rows';
import type { FormattingInstance } from './edit-instance-format';
import { effectiveFormattingRows } from './edit-style-admission';
import { textRangeBoundary } from './edit-text-range-commands';
import { fail } from './package-common';
import { decodeVisioPlainText } from './plain-text';
import { afterSections, attribute, children } from './sheet';
import {
	completeTextRow,
	OTHER_SHEET,
	TEXT_ROW_MARKER,
	type TextRowSection as Section,
} from './text-row-cells';
import { replaceText } from './text-row-order';

const refuse = (message: string): never => fail('UNSUPPORTED_TEXT_RANGE', message);

/** The rows that format only the chosen text, made ready for the formatting writer. */
export interface FormattedTextRange {
	/** The rows a command writes, by section; a section without an entry is written whole. */
	rows: ReadonlyMap<Section, ReadonlySet<string>>;
	/** Take the markers and rows back when the text already had the formatting. */
	discard(): void;
	/** Whether a changed cell (`Section.row.Cell`) is in a row made for the range. */
	made(name: string): boolean;
	/** Save the marked text and the rows made for it on a stencil instance. */
	commit(instance: FormattingInstance): void;
}

interface Token {
	node: Node;
	start: number;
	end: number;
	marker?: string;
}

function tokensOf(text: Element): { tokens: Token[]; stored: string } {
	const tokens: Token[] = [];
	let stored = '';
	for (const node of Array.from(text.childNodes)) {
		const start = stored.length;
		const name = node.nodeType === 1 ? (node as Element).localName : undefined;
		if (name === undefined || name === 'fld') stored += node.textContent ?? '';
		tokens.push({
			node,
			start,
			end: stored.length,
			...(name && name !== 'fld' ? { marker: name } : {}),
		});
	}
	return { tokens, stored };
}

/** Whether text of row `index` lies outside `start`..`end`. */
function usedOutside(
	tokens: readonly Token[],
	marker: string,
	index: string,
	start: number,
	end: number,
): boolean {
	let current = '0';
	for (const token of tokens) {
		if (token.marker === marker) current = attribute(token.node as Element, 'IX') ?? '0';
		else if (
			current === index &&
			token.end > token.start &&
			(token.start < start || token.end > end)
		)
			return true;
	}
	return false;
}

/**
 * Give the text between two offsets rows of its own: each row in effect there is copied to a new
 * one, and the `cp`, `pp` or `tp` markers point the range at the copies and what follows back at the
 * row it had. Text fields stay whole. `saveTextRows` numbers the rows afterwards.
 */
function splitSection(
	shape: Element,
	document: Element,
	section: Section,
	start: number,
	end: number,
	made: Set<string>,
	undo: (() => void)[],
): Set<string> {
	const text = children(shape, 'Text')[0]!;
	const marker = TEXT_ROW_MARKER[section];
	const { tokens } = tokensOf(text);
	for (const token of tokens)
		if (
			token.node.nodeType === 1 &&
			!token.marker &&
			((start > token.start && start < token.end) || (end > token.start && end < token.end))
		)
			refuse('Text fields are atomic: select a whole field to format it.');
	const all = effectiveFormattingRows(shape, document, section);
	const local = formattingRows(shape, section);
	let next = [...all.keys()].reduce((highest, index) => Math.max(highest, Number(index)), 0);
	const copies = new Map<string, string>();
	const copy = (index: string): string => {
		const known = copies.get(index);
		if (known !== undefined) return known;
		if (index !== '0' && !usedOutside(tokens, marker, index, start, end) && local.has(index)) {
			copies.set(index, index);
			return index;
		}
		const id = String(++next);
		const doc = shape.ownerDocument!;
		let parent = children(shape, 'Section').find((node) => attribute(node, 'N') === section);
		if (!parent) {
			parent = doc.createElementNS(shape.namespaceURI, 'Section');
			parent.setAttribute('N', section);
			shape.insertBefore(parent, afterSections(shape));
			const added = parent;
			undo.push(() => shape.removeChild(added));
		}
		const owner = parent;
		for (const row of children(owner, 'Row')) {
			if (attribute(row, 'IX') !== id) continue;
			const after = row.nextSibling;
			owner.removeChild(row);
			undo.push(() => owner.insertBefore(row, after));
		}
		const row = doc.createElementNS(shape.namespaceURI, 'Row');
		row.setAttribute('IX', id);
		for (const cell of completeTextRow(shape, section, all, index)) row.appendChild(cell);
		owner.appendChild(row);
		undo.push(() => owner.removeChild(row));
		copies.set(index, id);
		made.add(`${section}.${id}`);
		return id;
	};
	const make = (index: string): Element => {
		const node = text.ownerDocument!.createElementNS(text.namespaceURI, marker);
		node.setAttribute('IX', index);
		return node;
	};
	const marked = (at: number) =>
		tokens.some((token) => token.marker === marker && token.start === at);
	const output: Node[] = [];
	let current = '0';
	let opened = false;
	let closed = false;
	const open = () => {
		opened = true;
		if (!marked(start)) output.push(make(copy(current)));
	};
	const close = () => {
		closed = true;
		if (!marked(end)) output.push(make(current));
	};
	for (const token of tokens) {
		if (token.marker) {
			if (token.marker === marker) {
				current = attribute(token.node as Element, 'IX') ?? '0';
				const inside = token.start >= start && token.start < end;
				output.push(inside ? make(copy(current)) : token.node);
			} else output.push(token.node);
			continue;
		}
		let at = token.start;
		for (const cut of [start, end]) {
			if (cut < at || cut >= token.end) continue;
			if (cut === start ? opened : closed) continue;
			if (cut > at) {
				const head = token.node.cloneNode(false);
				head.nodeValue = (token.node.nodeValue ?? '').slice(at - token.start, cut - token.start);
				output.push(head);
			}
			at = cut;
			if (cut === start) open();
			else close();
		}
		if (at === token.start) output.push(token.node);
		else {
			const rest = token.node.cloneNode(false);
			rest.nodeValue = (token.node.nodeValue ?? '').slice(at - token.start);
			output.push(rest);
		}
	}
	replaceText(text, output);
	undo.push(() => shape.replaceChild(text, children(shape, 'Text')[0]!));
	return new Set(copies.values());
}

/** Point the text of `edit.range` at rows of its own, or `undefined` when it is all of the text. */
export function splitFormattingRange(
	shape: Element,
	document: Element,
	edit: VisioTextFormatEdit,
	sections: readonly Section[],
): FormattedTextRange | undefined {
	const range = edit.range;
	if (!range) return undefined;
	assertFormattingText(
		shape,
		effectiveFormattingRows(shape, document, 'Character'),
		effectiveFormattingRows(shape, document, 'Paragraph'),
	);
	const { tokens, stored } = tokensOf(children(shape, 'Text')[0]!);
	const logical = decodeVisioPlainText(stored);
	if (logical !== range.expectedText)
		fail('EDIT_STALE_TEXT', 'Original text no longer matches the formatting command.');
	const { start, end } = range;
	if (
		end > logical.length ||
		!textRangeBoundary(logical, start) ||
		!textRangeBoundary(logical, end)
	)
		fail('INVALID_EDIT', 'The formatted text range is outside the text.');
	if (
		tokens.some(
			(token) =>
				(token.marker === 'pp' || (token.marker === 'tp' && sections.includes('Tabs'))) &&
				token.start > 0 &&
				stored[token.start - 1] !== '\n',
		)
	)
		refuse('Paragraph and tab markers inside a paragraph cannot be edited.');
	const undo: (() => void)[] = [];
	const rows = new Map<Section, ReadonlySet<string>>();
	const made = new Set<string>();
	for (const section of sections) {
		let from = start;
		let to = end;
		if (section !== 'Character') {
			from = start ? stored.lastIndexOf('\n', start - 1) + 1 : 0;
			const last = stored.indexOf('\n', end > start ? end - 1 : end);
			to = last < 0 ? stored.length : last + 1;
		} else if (start === end) refuse('Select the characters to format.');
		// The stored terminator goes with the last character.
		if (to >= logical.length) to = stored.length;
		if (from > 0 || to < stored.length)
			rows.set(section, splitSection(shape, document, section, from, to, made, undo));
	}
	return {
		rows,
		discard() {
			for (const step of undo.reverse()) step();
		},
		made: (name) => made.has(name.split('.').slice(0, 2).join('.')),
		commit({ instance }) {
			const copy = children(shape, 'Text')[0]!.cloneNode(true);
			for (const path of made) {
				const [name, index] = path.split('.') as [Section, string];
				const row = formattingRows(shape, name).get(index)!.cloneNode(true) as Element;
				if (children(row, 'Cell').some((cell) => OTHER_SHEET.test(attribute(cell, 'F') ?? '')))
					refuse('This text takes its formatting from another part of the stencil shape.');
				let section = children(instance, 'Section').find((node) => attribute(node, 'N') === name);
				if (!section) {
					section = instance.ownerDocument!.createElementNS(instance.namespaceURI, 'Section');
					section.setAttribute('N', name);
					instance.insertBefore(section, afterSections(instance));
				}
				for (const old of children(section, 'Row'))
					if (attribute(old, 'IX') === index) section.removeChild(old);
				section.appendChild(row);
			}
			const old = children(instance, 'Text')[0];
			if (!old && children(instance, 'Section').some((node) => attribute(node, 'N') === 'Field'))
				refuse('This stencil shape overrides its master text fields.');
			if (old) instance.replaceChild(copy, old);
			else
				instance.insertBefore(
					copy,
					Array.from(instance.childNodes).find(
						(node) =>
							node.nodeType === 1 &&
							['Data1', 'Data2', 'Data3', 'ForeignData', 'Shapes'].includes(
								(node as Element).localName,
							),
					) ?? null,
				);
		},
	};
}
