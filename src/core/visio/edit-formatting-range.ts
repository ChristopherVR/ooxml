import type { VisioTextFormatEdit } from './edit-formatting-commands';
import { assertFormattingText, formattingRows } from './edit-formatting-rows';
import type { FormattingInstance } from './edit-instance-format';
import { effectiveFormattingRows } from './edit-style-admission';
import { textRangeBoundary } from './edit-text-range-commands';
import { fail } from './package-common';
import { decodeVisioPlainText } from './plain-text';
import { afterSections, attribute, children } from './sheet';

type Section = 'Character' | 'Paragraph' | 'Tabs';
const MARKER: Record<Section, 'cp' | 'pp' | 'tp'> = {
	Character: 'cp',
	Paragraph: 'pp',
	Tabs: 'tp',
};
const refuse = (message: string): never => fail('UNSUPPORTED_TEXT_RANGE', message);
const removeAll = (node: Element) => {
	while (node.firstChild) node.removeChild(node.firstChild);
};

/** The rows that format only the chosen text, made ready for the formatting writer. */
export interface FormattedTextRange {
	/** The rows a command writes, by section; a section without an entry is written whole. */
	rows: ReadonlyMap<Section, ReadonlySet<string>>;
	/** Take the markers and rows back when the text already had the formatting. */
	discard(): void;
	/** Save the markers and the copied rows on a stencil instance; `changed` is still to be saved. */
	names(instance: FormattingInstance, changed: Iterable<string>): string[];
	/** The marked text, for the instance. */
	commitText(instance: FormattingInstance): void;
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
 * row it had. Text fields stay whole.
 */
function splitSection(
	shape: Element,
	document: Element,
	section: Section,
	start: number,
	end: number,
	sources: Map<string, string>,
): Set<string> {
	const text = children(shape, 'Text')[0]!;
	const marker = MARKER[section];
	const { tokens } = tokensOf(text);
	for (const token of tokens)
		if (
			token.node.nodeType === 1 &&
			!token.marker &&
			((start > token.start && start < token.end) || (end > token.start && end < token.end))
		)
			refuse('Text fields are atomic: select a whole field to format it.');
	const all = effectiveFormattingRows(shape, document, section);
	const bare = shape.cloneNode(false) as Element;
	const base = effectiveFormattingRows(bare, document, section);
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
		// Rows that a style numbers itself would lend a copy the cells of another row.
		if (index !== '0' && base.has(index))
			refuse('This text is formatted by a numbered row of its style.');
		const id = String(++next);
		const doc = shape.ownerDocument!;
		let parent = children(shape, 'Section').find((node) => attribute(node, 'N') === section);
		if (!parent) {
			parent = doc.createElementNS(shape.namespaceURI, 'Section');
			parent.setAttribute('N', section);
			shape.insertBefore(parent, afterSections(shape));
		}
		const row = (local.get(index)?.cloneNode(true) ??
			doc.createElementNS(shape.namespaceURI, 'Row')) as Element;
		row.setAttribute('IX', id);
		parent.appendChild(row);
		copies.set(index, id);
		sources.set(`${section}.${id}`, index);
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
	removeAll(text);
	for (const node of output) text.appendChild(node);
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
	const text = children(shape, 'Text')[0]!;
	const { tokens, stored } = tokensOf(text);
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
	const saved = shape.cloneNode(true) as Element;
	const rows = new Map<Section, ReadonlySet<string>>();
	const sources = new Map<string, string>();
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
			rows.set(section, splitSection(shape, document, section, from, to, sources));
	}
	return {
		rows,
		discard() {
			removeAll(shape);
			for (const node of Array.from(saved.childNodes)) shape.appendChild(node);
		},
		names(instance, changed) {
			const written = new Set([...changed].map((name) => name.split('.').slice(0, 2).join('.')));
			const result: string[] = [];
			for (const [path, source] of sources) {
				const [section, index] = path.split('.') as [Section, string];
				const cells = (sheet: Element, row: string) =>
					children(formattingRows(sheet, section).get(row), 'Cell');
				// A new row starts from the master's row zero, so a copy of it adds the local cells only.
				const own = cells(instance.instance, '0').filter((cell) => attribute(cell, 'F') !== 'Inh');
				const all = cells(shape, index);
				const from = source === '0' && (own.length || written.has(path)) ? own : all;
				if (!from.length && !written.has(path))
					refuse('The formatting of this text comes from a style and cannot be split.');
				for (const cell of from) {
					const name = attribute(cell, 'N')!;
					const copied = all.find((item) => attribute(item, 'N') === name);
					if (/\bSheet\.\d+!/i.test(attribute(copied, 'F') ?? ''))
						refuse('This text takes its formatting from another part of the stencil shape.');
					result.push(`${path}.${name}`);
				}
			}
			return result;
		},
		commitText({ instance }) {
			const copy = text.cloneNode(true);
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
