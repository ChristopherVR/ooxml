// "Limit formatting to a selection of styles" (`w:documentProtection w:formatting` with
// `w:enforcement`, ECMA-376 Part 1, 17.15.1.29): the policy, and what it does to pasted content.
// While it is enforced, direct character and paragraph formatting is refused and only styles that
// are not locked (`w:locked` on a style or in the latent style table) can be applied.
// `formatting-changes.ts` judges edits against it.
import { Fragment, Slice, type Mark, type Node } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';
import { DIRECT_RUN_PROPERTY_KEYS } from '../run-formatting';
import { sameJson } from './run-compare';
import { PARAGRAPH_FORMAT_KEYS } from '../restore-paragraph-format';
import { RUN_FORMAT_MARKS } from './inline-formatting';
import { inlineRunProperties } from './inline-run-properties';

/**
 * The paragraph attributes that are direct formatting: those a formatting revision restores, and
 * those only the editor's schema splits off. Any other attribute (ids, revisions, bookmarks,
 * content controls, whatever is added later) is not judged.
 */
const PARAGRAPH_FORMAT_ATTRIBUTES: readonly string[] = [
	...PARAGRAPH_FORMAT_KEYS.filter((key) => key !== 'style'),
	...['numId', 'ilvl', 'listSuffix', 'listIndentLeftTwips', 'listHangingTwips'],
	...['listFirstLineTwips', 'kinsoku', 'wordWrap', 'autoSpaceDE', 'autoSpaceDN', 'overflowPunct'],
	...['snapToGrid', 'shadingThemeFill'],
];
const isFormatMark = ({ type }: Mark): boolean => RUN_FORMAT_MARKS.has(type.name);

/** Formatting reduced to what is compared: the style, and the direct formatting as text. */
export interface Formatting {
	style: string;
	/** Empty when there is no direct formatting. */
	direct: string;
}

function formatting(style: unknown, entries: [string, unknown][]): Formatting {
	const set = entries.filter(([, value]) => value != null);
	return {
		style: typeof style === 'string' ? style : '',
		direct: set.length ? JSON.stringify(set) : '',
	};
}
const runProperties = (values: Record<string, unknown>): [string, unknown][] =>
	DIRECT_RUN_PROPERTY_KEYS.filter((key) => key !== 'style').map((key) => [key, values[key]]);

/** The character formatting in `marks`. */
export function markFormatting(marks: readonly Mark[]): Formatting {
	const entries: [string, unknown][] = [];
	let style: unknown;
	for (const { type, attrs } of marks)
		if (type.name === 'characterStyle') style = attrs.id;
		// This mark also holds what is not formatting: revisions, symbols, the source's properties.
		else if (type.name === 'runProperties') entries.push(...runProperties(attrs.props ?? {}));
		else if (RUN_FORMAT_MARKS.has(type.name)) entries.push([type.name, attrs]);
	// Marks sort by schema rank, so equal formatting gives equal text.
	return formatting(style, entries);
}

/** The formatting of an inline node: a text's marks, or the run properties an atom keeps. */
export function inlineFormatting(node: Node): Formatting {
	if (node.isText || !node.type.spec.attrs?.format) return markFormatting(node.marks);
	const properties = inlineRunProperties(node) as Record<string, unknown>;
	return formatting(properties.style, runProperties(properties));
}

/** The direct formatting and style of a paragraph. */
export const paragraphFormatting = ({ attrs }: Node): Formatting =>
	formatting(
		attrs.style,
		PARAGRAPH_FORMAT_ATTRIBUTES.map((key) => [key, attrs[key]]),
	);

/** Whether `before` and `after` differ only in that an emptied paragraph left its list. */
export const leavesList = (before: Node, after: Node): boolean =>
	after.content.size === 0 &&
	after.attrs.numId == null &&
	PARAGRAPH_FORMAT_ATTRIBUTES.every(
		(key) => /^(?:numId|ilvl|list)/u.test(key) || sameJson(before.attrs[key], after.attrs[key]),
	);

/** The marks text typed over the selection takes. */
const caretMarks = ({ selection, storedMarks }: EditorState): readonly Mark[] =>
	storedMarks ??
	(selection.empty ? null : selection.$from.marksAcross(selection.$to)) ??
	selection.$from.marks();

/**
 * Takes the direct formatting off content pasted into a document with formatting protection.
 * Text that goes into a paragraph takes the formatting at the caret, like typing; pasted
 * paragraphs keep the styles that may be applied and nothing else.
 */
export function stripPastedFormatting(
	slice: Slice,
	locked: (styleId: string) => boolean,
	state: EditorState,
	plain = false,
): Slice {
	const { content } = slice;
	const inline =
		plain || content.firstChild?.isInline || (content.childCount === 1 && slice.openStart > 0);
	const caret = inline ? caretMarks(state).filter(isFormatMark) : [];
	const text = (node: Node): Node => {
		const style = node.marks.find(({ type }) => type.name === 'characterStyle');
		const kept = node.marks.filter((mark) => !isFormatMark(mark));
		const own = style && !locked(String(style.attrs.id)) ? [style] : caret;
		return node.mark(own.reduce<readonly Mark[]>((marks, mark) => mark.addToSet(marks), kept));
	};
	const clean = (fragment: Fragment): Fragment => {
		const nodes: Node[] = [];
		fragment.forEach((node) => {
			if (node.isText) nodes.push(text(node));
			else if (node.type.name === 'paragraph') {
				const attrs: Record<string, unknown> = { ...node.attrs };
				for (const key of PARAGRAPH_FORMAT_ATTRIBUTES) delete attrs[key];
				if (locked(String(attrs.style ?? ''))) delete attrs.style;
				nodes.push(node.type.create(attrs, clean(node.content), node.marks));
			} else nodes.push(node.copy(clean(node.content)));
		});
		return Fragment.fromArray(nodes);
	};
	return new Slice(clean(content), slice.openStart, slice.openEnd);
}
