// Enforces "Limit formatting to a selection of styles" (`w:documentProtection w:formatting` with
// `w:enforcement`, ECMA-376 Part 1, 17.15.1.29). While it is enforced, direct character and
// paragraph formatting is refused and only styles that are not locked (`w:locked` on a style or in
// the latent style table, 17.7.4.5 and 17.7.4.8) can be applied. Typing keeps the formatting of
// the text around it, a paragraph split copies the paragraph, undo and redo only put back what
// was there, and remote updates are never judged here (the peer's own editor decided).
import { Fragment, Slice, type Mark, type Node } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import {
	AddMarkStep,
	AttrStep,
	RemoveMarkStep,
	ReplaceAroundStep,
	ReplaceStep,
} from 'prosemirror-transform';
import { latentStyleLocked } from '../builtin-styles';
import type { DocumentProtection } from '../form-field-model';
import type { LatentStyles } from '../latent-styles';
import type { CharacterStyleDefinition } from '../run-style-model';
import type { ParagraphStyleDefinition } from '../model-paragraph';
import { RUN_FORMAT_MARKS } from './inline-formatting';

/** Whether formatting protection is enforced (it is independent of the editing restriction). */
export const formattingRestricted = (protection: DocumentProtection | undefined): boolean =>
	Boolean(protection?.enforced && protection.formatting);

/** The model parts that say whether a style is locked. */
export interface StyleLockSource {
	paragraphStyles?: { styles: Record<string, Pick<ParagraphStyleDefinition, 'locked'>> };
	characterStyles?: { styles: Record<string, Pick<CharacterStyleDefinition, 'locked'>> };
	latentStyles?: LatentStyles;
}

/** Whether style `id` is locked: its own `w:locked`, or for an undefined built-in, the latent table's. */
export function isStyleLocked(source: StyleLockSource, id: string): boolean {
	const own = source.paragraphStyles?.styles[id] ?? source.characterStyles?.styles[id];
	return own ? own.locked === true : latentStyleLocked(source.latentStyles, id);
}

/** Paragraph attributes that are bookkeeping, not formatting. */
const PARAGRAPH_BOOKKEEPING = new Set([
	'id',
	'permissions',
	'bookmarks',
	'bookmarkAnchors',
	'contentControl',
	'outerContentControls',
	'markRevision',
	'markInsertion',
	'listLabelText',
	'restoredParagraphPropertiesXml',
	'sourceParagraphPropertiesXml',
]);
/** Attributes that list membership lives in; clearing them on an empty paragraph leaves the list. */
const LIST_ATTRIBUTES = new Set(['numId', 'ilvl', 'listIndentLeftTwips', 'listHangingTwips']);

const same = (a: unknown, b: unknown) => a === b || JSON.stringify(a) === JSON.stringify(b);

/** The styles the user may apply: formatting protection leaves out the locked ones. */
export const allowedStyles = <T extends { id: string }>(
	model: StyleLockSource & { protection?: DocumentProtection },
	styles: T[],
): T[] =>
	formattingRestricted(model.protection)
		? styles.filter((style) => !isStyleLocked(model, style.id))
		: styles;

type Locked = (styleId: string) => boolean;

/** Whether a paragraph may change from `before` to `after` (a changed `style` must be allowed). */
function paragraphChangeAllowed(
	before: Node,
	attrs: Record<string, unknown>,
	locked: Locked,
): boolean {
	for (const [key, value] of Object.entries(attrs)) {
		if (same(before.attrs[key], value) || PARAGRAPH_BOOKKEEPING.has(key)) continue;
		if (key === 'style') {
			if (!value || !locked(String(value))) continue;
			return false;
		}
		if (LIST_ATTRIBUTES.has(key) && value == null && before.content.size === 0) continue;
		return false;
	}
	return true;
}

/** The marks an insertion at `pos` inherits: the text around it and the pending stored marks. */
function contextMarks(doc: Node, pos: number, stored: readonly Mark[] | null): Mark[] {
	const $pos = doc.resolve(pos);
	return [
		...$pos.marks(),
		...($pos.nodeBefore?.marks ?? []),
		...($pos.nodeAfter?.marks ?? []),
		...(stored ?? []),
	];
}

const markAllowed = (mark: Mark, context: readonly Mark[], locked: Locked): boolean =>
	!RUN_FORMAT_MARKS.has(mark.type.name) ||
	context.some((other) => other.eq(mark)) ||
	(mark.type.name === 'characterStyle' && !locked(String(mark.attrs.id)));

/** Whether the slice inserted at `pos` carries only formatting that the place already has. */
function sliceAllowed(
	slice: Slice,
	doc: Node,
	from: number,
	to: number,
	stored: readonly Mark[] | null,
	locked: Locked,
): boolean {
	const marks = contextMarks(doc, from, stored);
	const parents = [doc.resolve(from).parent, doc.resolve(to).parent];
	let ok = true;
	slice.content.descendants((node) => {
		if (!ok) return false;
		if (node.isText) ok = node.marks.every((mark) => markAllowed(mark, marks, locked));
		else if (node.type.name === 'paragraph')
			ok =
				parents.some((parent) => {
					const defaults = node.type.spec.attrs ?? {};
					const wanted = Object.fromEntries(
						Object.entries(node.attrs).filter(
							([key, value]) => !same(value, (defaults[key] as { default?: unknown })?.default),
						),
					);
					return paragraphChangeAllowed(parent, wanted, locked);
				}) || paragraphChangeAllowed(node.type.create(), node.attrs, locked);
		return ok;
	});
	return ok;
}

/**
 * Whether the local transaction keeps to the formatting restriction. Run it only while
 * {@link formattingRestricted}; `locked` says whether a style id may not be applied.
 */
export function formattingTransactionAllowed(
	tr: Transaction,
	state: EditorState,
	locked: Locked,
): boolean {
	// Undo and redo only restore what an earlier, allowed edit or the file had.
	if (tr.getMeta('history$') !== undefined) return true;
	if (tr.storedMarksSet && tr.storedMarks) {
		const here = tr.selection.$from.marks();
		if (!tr.storedMarks.every((mark) => markAllowed(mark, here, locked))) return false;
	}
	return tr.steps.every((step, index) => {
		const before = tr.docs[index]!;
		if (step instanceof AddMarkStep || step instanceof RemoveMarkStep) {
			const mark = (step as unknown as { mark: Mark }).mark;
			if (!RUN_FORMAT_MARKS.has(mark.type.name)) return true;
			if (mark.type.name !== 'characterStyle') return false;
			return step instanceof RemoveMarkStep || !locked(String(mark.attrs.id));
		}
		if (step instanceof AttrStep) {
			const { pos, attr, value } = step as unknown as { pos: number; attr: string; value: unknown };
			const node = before.nodeAt(pos);
			if (node?.type.name === 'paragraph')
				return paragraphChangeAllowed(node, { [attr]: value }, locked);
			return attr === 'id' || !node?.type.spec.attrs?.format;
		}
		if (step instanceof ReplaceAroundStep) {
			const { from, to, slice } = step as unknown as { from: number; to: number; slice: Slice };
			const old = before.nodeAt(from);
			const next = slice.content.firstChild;
			if (old?.type.name === 'paragraph' && next?.type.name === 'paragraph')
				return paragraphChangeAllowed(old, next.attrs, locked);
			return sliceAllowed(slice, before, from, to, state.storedMarks, locked);
		}
		if (step instanceof ReplaceStep) {
			const { from, to, slice } = step as unknown as { from: number; to: number; slice: Slice };
			return sliceAllowed(slice, before, from, to, index ? null : state.storedMarks, locked);
		}
		return true;
	});
}

/**
 * Takes the direct formatting off pasted content: its text keeps no character formatting (a
 * character style that may be applied stays) and its paragraphs take the style they have, if it
 * may be applied, but no direct paragraph formatting, as Word pastes into a protected document.
 */
export function stripPastedFormatting(slice: Slice, locked: Locked): Slice {
	const clean = (fragment: Fragment): Fragment => {
		const nodes: Node[] = [];
		fragment.forEach((node) => {
			if (node.isText) {
				nodes.push(node.mark(node.marks.filter((mark) => markAllowed(mark, [], locked))));
			} else if (node.type.name === 'paragraph') {
				const attrs: Record<string, unknown> = {};
				for (const key of Object.keys(node.attrs))
					if (
						PARAGRAPH_BOOKKEEPING.has(key) ||
						(key === 'style' && !locked(String(node.attrs[key])))
					)
						attrs[key] = node.attrs[key];
				nodes.push(node.type.create(attrs, clean(node.content), node.marks));
			} else nodes.push(node.copy(clean(node.content)));
		});
		return Fragment.fromArray(nodes);
	};
	return new Slice(clean(slice.content), slice.openStart, slice.openEnd);
}
