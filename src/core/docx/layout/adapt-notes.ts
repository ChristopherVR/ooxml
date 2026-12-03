import {
	formatNoteNumber,
	numberNotesInOrder,
	type Block,
	type DocumentModel,
	type Note,
	type Paragraph,
} from '../index';
import type { LayoutBlock, LayoutNote } from './input';

type NoteKind = 'footnote' | 'endnote';
type AdaptNoteBlock = (block: Block, label: string) => LayoutBlock;

/** Note numbers as Word shows them: in reference order, in each kind's number format. */
export function noteLabels(model: DocumentModel): (kind: NoteKind, id: string) => string {
	const order = {
		footnote: numberNotesInOrder(model.blocks, 'footnote'),
		endnote: numberNotesInOrder(model.blocks, 'endnote'),
	};
	return (kind, id) => {
		const number = order[kind].get(id);
		if (number === undefined) return '';
		return formatNoteNumber(
			number,
			kind === 'footnote'
				? (model.footnoteNumFmt ?? 'decimal')
				: (model.endnoteNumFmt ?? 'lowerRoman'),
		);
	};
}

/** A note's number mark (`w:footnoteRef`) shows its label in paragraphs and table cells. */
function adaptNote(note: Note, label: string, adaptBlock: AdaptNoteBlock): LayoutBlock[] {
	return note.blocks.map((block) => adaptBlock(block, label));
}

/** The footnotes a paragraph references, laid out at the bottom of the page it starts on. */
export function paragraphFootnotes(
	paragraph: Paragraph,
	model: DocumentModel,
	label: (kind: NoteKind, id: string) => string,
	adaptBlock: AdaptNoteBlock,
): LayoutNote[] {
	const notes: LayoutNote[] = [];
	for (const run of paragraph.runs) {
		const reference = run.noteReference;
		if (reference?.kind !== 'footnote') continue;
		const note = model.footnotes?.find((item) => item.id === reference.id);
		if (!note) continue;
		const blocks = adaptNote(note, label('footnote', note.id), adaptBlock);
		notes.push({
			id: note.id,
			paragraphs: blocks.filter((block) => block.kind === 'paragraph'),
			...(blocks.some((block) => block.kind === 'table') ? { blocks } : {}),
		});
	}
	return notes;
}

/** Endnotes in reference order, placed after the document's last paragraph as Word does. */
export function endnoteBlocks(
	model: DocumentModel,
	label: (kind: NoteKind, id: string) => string,
	adaptBlock: AdaptNoteBlock,
): LayoutBlock[] {
	const order = numberNotesInOrder(model.blocks, 'endnote');
	return [...order.keys()].flatMap((id) => {
		const note = model.endnotes?.find((item) => item.id === id);
		return note ? adaptNote(note, label('endnote', id), adaptBlock) : [];
	});
}
