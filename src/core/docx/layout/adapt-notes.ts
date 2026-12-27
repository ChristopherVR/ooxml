import {
	formatNoteNumber,
	type Block,
	type DocumentModel,
	type Note,
	type Paragraph,
	type SectionProperties,
} from '../index';
import { noteReferencesInOrder } from '../notes';
import type { LayoutBlock, LayoutNote } from './input';
import { noteStorySpacing } from './note-spacing';

type NoteKind = 'footnote' | 'endnote';
type AdaptNoteBlock = (block: Block, label: string) => LayoutBlock;

/** Note labels in first-reference order, using literal marks without consuming a number. */
export function noteLabels(model: DocumentModel): (kind: NoteKind, id: string) => string {
	const kinds = ['footnote', 'endnote'] as const;
	const labels = { footnote: new Map<string, string>(), endnote: new Map<string, string>() };
	const sections = endnoteSections(model);
	for (const kind of kinds) {
		const format =
			kind === 'footnote'
				? (model.footnoteNumFmt ?? 'decimal')
				: (model.endnoteNumFmt ?? 'lowerRoman');
		let number = 0;
		for (const [id, reference] of noteReferencesInOrder(model.blocks, kind)) {
			// An endnote takes the format of the section that references it (M-100: decimal in the
			// section, lower Roman by default in the settings).
			const own =
				kind === 'endnote' ? model.sections?.[sections.get(id) ?? -1]?.endnoteNumFmt : undefined;
			labels[kind].set(id, reference.customMark ?? formatNoteNumber(++number, own ?? format));
		}
	}
	return (kind, id) => labels[kind].get(id) ?? '';
}

/** The section each endnote is first referenced in, by index in `model.sections`. */
export function endnoteSections(model: DocumentModel): Map<string, number> {
	const result = new Map<string, number>();
	const sections = model.sections ?? [];
	if (!sections.length) return result;
	let start = 0;
	for (const [index, section] of sections.entries()) {
		const last = index + 1 < sections.length;
		const end = last
			? model.blocks.findIndex((block, at) => at >= start && block.id === section.endsAtBlockId) + 1
			: model.blocks.length;
		if (end <= 0) continue;
		for (const id of noteReferencesInOrder(model.blocks.slice(start, end), 'endnote').keys())
			if (!result.has(id)) result.set(id, index);
		start = end;
	}
	return result;
}

/** A note's number mark (`w:footnoteRef`) shows its label in paragraphs and table cells. */
function adaptNote(note: Note, label: string, adaptBlock: AdaptNoteBlock): LayoutBlock[] {
	return note.blocks.map((block) => adaptBlock(block, label));
}

/** The footnotes a paragraph references, laid out at the bottom of the page it starts on. */
export function footnotesByParagraph(
	model: DocumentModel,
	label: (kind: NoteKind, id: string) => string,
	adaptBlock: AdaptNoteBlock,
	addParagraphSpacing: boolean,
): (paragraph: Paragraph) => LayoutNote[] {
	let ordered: Note[] | undefined;
	const adapted = new Map<Note, LayoutBlock[]>();
	const blocksOf = (note: Note | undefined): LayoutBlock[] | undefined => {
		if (!note) return undefined;
		let blocks = adapted.get(note);
		if (!blocks)
			adapted.set(note, (blocks = adaptNote(note, label('footnote', note.id), adaptBlock)));
		return blocks;
	};
	return (paragraph) =>
		paragraph.runs.flatMap(({ noteReference: reference }): LayoutNote[] => {
			if (reference?.kind !== 'footnote') return [];
			const note = model.footnotes?.find((item) => item.id === reference.id);
			if (!note) return [];
			ordered ??= notesInReferenceOrder(model, 'footnote');
			const at = ordered.indexOf(note);
			const blocks = noteStorySpacing(
				blocksOf(note)!,
				at > 0 ? blocksOf(ordered[at - 1])?.at(-1) : undefined,
				at >= 0 ? blocksOf(ordered[at + 1])?.[0] : undefined,
				addParagraphSpacing,
			);
			return [
				{
					id: note.id,
					paragraphs: blocks.filter((block) => block.kind === 'paragraph'),
					...(blocks.some((block) => block.kind === 'table') ? { blocks } : {}),
					...(addParagraphSpacing ? { addParagraphSpacing: true as const } : {}),
				},
			];
		});
}

/** The notes of a kind in the order the body references them, each once. */
export function notesInReferenceOrder(model: DocumentModel, kind: NoteKind): Note[] {
	const byId = new Map(
		(kind === 'footnote' ? model.footnotes : model.endnotes)?.map((note) => [note.id, note]),
	);
	return [...noteReferencesInOrder(model.blocks, kind).keys()].flatMap((id) => byId.get(id) ?? []);
}

/** Endnotes in reference order, placed after the document's last paragraph as Word does. */
export function endnoteBlocks(
	model: DocumentModel,
	label: (kind: NoteKind, id: string) => string,
	adaptBlock: AdaptNoteBlock,
): LayoutBlock[] {
	return endnoteGroups(model, label, adaptBlock).flatMap((group) => group.blocks);
}

/** Each endnote's blocks, in reference order. */
export function endnoteGroups(
	model: DocumentModel,
	label: (kind: NoteKind, id: string) => string,
	adaptBlock: AdaptNoteBlock,
): { id: string; blocks: LayoutBlock[] }[] {
	return notesInReferenceOrder(model, 'endnote').map((note) => ({
		id: note.id,
		blocks: adaptNote(note, label('endnote', note.id), adaptBlock),
	}));
}

/**
 * The endnote blocks laid out after each section's last paragraph, by section index, for
 * `w:endnotePr/w:pos` sectEnd. A section with `w:noEndnote` passes its endnotes on to the next;
 * an endnote whose section is unknown (`where` has no entry for it) goes to the last section
 * rather than out of the layout.
 */
export function endnotesAtSectionEnds(
	sections: readonly Pick<SectionProperties, 'noEndnote'>[],
	groups: readonly { id: string; blocks: LayoutBlock[] }[],
	where: ReadonlyMap<string, number>,
): Map<number, LayoutBlock[]> {
	const result = new Map<number, LayoutBlock[]>();
	const lastIndex = sections.length - 1;
	let carried: LayoutBlock[] = [];
	for (const [index, section] of sections.entries()) {
		const own = groups.filter((group) => {
			const at = where.get(group.id);
			return at === index || (index === lastIndex && (at === undefined || at > lastIndex));
		});
		carried = [...carried, ...own.flatMap((group) => group.blocks)];
		if (section.noEndnote && index < lastIndex) continue;
		result.set(index, carried);
		carried = [];
	}
	return result;
}
