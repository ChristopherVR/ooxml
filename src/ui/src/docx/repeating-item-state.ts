// The repeating section item around the caret, read from the editor's document: what the context
// menu offers and where the plus button goes. The edit itself is `repeating-sections.ts`.
import { repeatingSectionProperties, type ContentControl } from 'ooxml-core/docx';
import { controlSpans, type ControlSpan } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection, type EditorState } from 'prosemirror-state';
import { schema } from './schema';

interface Chain {
	contentControl?: ContentControl | null;
	outerContentControls?: ContentControl[] | null;
}

/** The controls around a paragraph, table or row, outermost first. */
function chainOf(node: ProseMirrorNode): readonly ContentControl[] {
	const held: Chain | null = node.type.name === 'tableRow' ? node.attrs.properties : node.attrs;
	const own = node.type.name === 'tableCell' ? undefined : held?.contentControl;
	return own ? [...(held?.outerContentControls ?? []), own] : [];
}

/** The id of the paragraph around `pos`; empty outside one. */
export const paragraphIdAt = (state: EditorState, pos: number): string => {
	const at = state.doc.resolve(pos);
	for (let depth = at.depth; depth > 0; depth--)
		if (at.node(depth).type === schema.nodes.paragraph) return String(at.node(depth).attrs.id);
	return '';
};

export interface RepeatingItem {
	/** The item control's id. */
	id: string;
	/** What the section calls its items (`w15:sectionTitle`). */
	title?: string;
	/** The section forbids adding and deleting items. */
	fixed: boolean;
	/** How many items the section has. */
	count: number;
	/** The end of the item's last paragraph. */
	end: number;
	/** The item is in a table whose rows this editor cannot change. */
	lockedTable: boolean;
}

/** The innermost repeating section item around the selection. */
export function repeatingItemAt({
	selection,
}: Pick<EditorState, 'selection'>): RepeatingItem | undefined {
	const { $from } = selection;
	for (let depth = $from.depth; depth > 0; depth--) {
		const chain = chainOf($from.node(depth));
		let at = chain.length - 1;
		while (
			at > 0 &&
			(chain[at]!.kind !== 'repeatingSectionItem' || chain[at - 1]!.kind !== 'repeatingSection')
		)
			at--;
		if (at < 1) continue;
		const item = chain[at]!;
		const section = chain[at - 1]!;
		const parent = $from.node(depth - 1);
		const chains: (readonly ContentControl[])[] = [];
		parent.forEach((child) => chains.push(chainOf(child)));
		const index = $from.index(depth - 1);
		const within = (i: number, level: number, control: ContentControl) =>
			chains[i]?.[level]?.id === control.id;
		let last = index;
		while (within(last + 1, at, item)) last++;
		let from = index;
		let to = index;
		while (within(from - 1, at - 1, section)) from--;
		while (within(to + 1, at - 1, section)) to++;
		const items = new Set(chains.slice(from, to + 1).map((other) => other[at]?.id));
		let end = $from.posAtIndex(last + 1, depth - 1);
		let node = $from.doc.resolve(end).nodeBefore;
		while (node && !node.isTextblock) {
			end--;
			node = node.lastChild;
		}
		let lockedTable = false;
		for (let d = depth - 1; d > 0; d--) {
			const { type, attrs } = $from.node(d);
			if (type === schema.nodes.table)
				lockedTable ||= attrs.structureEditable === false && !attrs.restructurable;
		}
		const { title, fixedItems } = repeatingSectionProperties(section);
		return {
			id: item.id,
			...(title && { title }),
			fixed: Boolean(fixedItems),
			count: items.size,
			end: end - 1,
			lockedTable,
		};
	}
	return undefined;
}

/** The picture control of the selected picture. */
export function selectedPictureControl(state: EditorState): ContentControl | undefined {
	const { selection } = state;
	if (!(selection instanceof NodeSelection) || selection.node.type !== schema.nodes.image)
		return undefined;
	const { format } = selection.node.attrs;
	if (typeof format !== 'string') return undefined;
	const control = (JSON.parse(format) as Chain).contentControl;
	return control?.kind === 'picture' ? control : undefined;
}

/** The innermost building block gallery control that the caret touches, or that holds the selection. */
export const galleryControlAt = ({ doc, selection }: EditorState): ControlSpan | undefined =>
	controlSpans(doc)
		.filter(
			({ control, from, to }) =>
				control.kind === 'docPartList' && from <= selection.from && to >= selection.to,
		)
		.at(-1);
