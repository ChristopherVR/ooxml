import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	formatNoteNumber,
	planNoteConversion,
	retargetNoteReference,
	type DocumentModel,
	type Note,
	type NoteConversionPlan,
	type NoteSelection,
	type Paragraph,
	type TextRun,
} from 'ooxml-core/docx';
import { schema } from './schema';
import {
	DERIVED_TRANSACTION_META,
	isSharedDocument,
	sharedNoteId,
	inlineNodeRun,
	notePartsJson,
	NotePartsStep,
	restoreNoteParts,
	runToInlineNodes,
} from 'ooxml-core/docx/ui';

export type NoteKind = 'footnote' | 'endnote';

const STYLES: Record<NoteKind, { text: string; reference: string }> = {
	footnote: { text: 'FootnoteText', reference: 'FootnoteReference' },
	endnote: { text: 'EndnoteText', reference: 'EndnoteReference' },
};

/**
 * The next free note id: Word numbers user notes from 1 (separators use -1 and 0). `reserved`
 * holds the ids of the special notes the model keeps apart, such as a continuation notice that
 * Word saves as id 1, so a new note never takes over their element.
 */
export function nextNoteId(notes: Note[] | undefined, reserved: Iterable<string> = []): string {
	const used = [...(notes ?? []).map((note) => note.id), ...reserved]
		.map(Number)
		.filter(Number.isFinite);
	return String(Math.max(0, ...used) + 1);
}

/** The ids of the separator stories of a note kind, which ordinary notes must not reuse. */
function specialNoteIds(model: DocumentModel, kind: NoteKind): string[] {
	const stories = kind === 'footnote' ? model.footnoteSeparators : undefined;
	return Object.values(stories ?? {}).flatMap((note) => (note ? [note.id] : []));
}

/** The formatting Word gives a note reference and a note's own number mark. */
function referenceFormatting(
	model: DocumentModel,
	kind: NoteKind,
): Pick<TextRun, 'verticalAlign' | 'style'> {
	const style = STYLES[kind].reference;
	return {
		verticalAlign: 'superscript',
		...(model.characterStyles?.styles[style] ? { style } : {}),
	};
}

/** An id for a new note, reserving those of separator stories, and where the model keeps it. */
export function newNoteId(model: DocumentModel, kind: NoteKind, shared: boolean) {
	const key = kind === 'footnote' ? 'footnotes' : 'endnotes';
	const reserved = specialNoteIds(model, kind);
	const id = shared
		? sharedNoteId([...(model[key] ?? []).map((note) => note.id), ...reserved])
		: nextNoteId(model[key], reserved);
	return { key, id, prefix: `${kind === 'footnote' ? 'fn' : 'en'}${id}-p` } as const;
}

/** Create the reference and number mark together. `shared` is whether others edit the document too. */
export function createNote(
	model: DocumentModel,
	kind: NoteKind,
	body?: Paragraph[],
	shared = false,
) {
	const { key, id, prefix } = newNoteId(model, kind, shared);
	const formatting = referenceFormatting(model, kind);
	const textStyle = STYLES[kind].text;
	const paragraph: Paragraph = {
		type: 'paragraph',
		id: `${prefix}0`,
		runs: [{ text: '', noteMark: kind, ...formatting }, { text: ' ' }],
		...(model.paragraphStyles?.styles[textStyle] ? { style: textStyle } : {}),
	};
	const [first, ...rest] = body ?? [];
	if (first) {
		const runs = first.runs;
		if (/^\s/.test(runs[0]?.text ?? '')) paragraph.runs.pop();
		paragraph.runs.push(...runs);
	}
	const note: Note = {
		id,
		blocks: [
			{ ...paragraph, ...first, id: paragraph.id, runs: paragraph.runs },
			...rest.map((block, i) => ({ ...block, id: `${prefix}${i + 1}` })),
		],
	};
	return { key, note, format: JSON.stringify(formatting) } as const;
}

/** Insert a note and its superscript reference as a single edit. */
export function insertNote(
	view: EditorView,
	model: DocumentModel,
	kind: NoteKind,
): { model: DocumentModel; id: string } {
	const { note, key, format } = createNote(model, kind, undefined, isSharedDocument(view.state));
	const { id } = note;
	const next: DocumentModel = { ...model, [key]: [...(model[key] ?? []), note] };
	const reference = schema.nodes.noteReference.create({
		kind,
		id,
		number: 1,
		format,
	});
	view.dispatch(
		view.state.tr
			.replaceSelectionWith(reference, false)
			.step(new NotePartsStep(notePartsJson(next)))
			.scrollIntoView(),
	);
	return { model: next, id };
}

/** The note reference touching the caret (a right-click beside it), or undefined. */
export function noteReferenceAtSelection(
	view: EditorView,
): { kind: NoteKind; id: string } | undefined {
	const { $from, empty } = view.state.selection;
	if (!empty) return undefined;
	for (const node of [$from.nodeAfter, $from.nodeBefore])
		if (node?.type === schema.nodes.noteReference)
			return {
				kind: node.attrs.kind === 'endnote' ? 'endnote' : 'footnote',
				id: String(node.attrs.id),
			};
	return undefined;
}

/**
 * Word's Convert Notes and "Convert to Endnote/Footnote": moves the selected notes to the other
 * part and retargets their references in one undoable transaction. `reservedIds` are the ids
 * each part holds on disk, so a moved note never takes over a deleted note's element.
 */
export function convertNotesInView(
	view: EditorView,
	model: DocumentModel,
	selection: NoteSelection,
	reservedIds?: Partial<Record<NoteKind, Iterable<string>>>,
): NoteConversionPlan {
	const parts = restoreNoteParts(view.state.doc.attrs.noteParts, model);
	const used = new Set([
		...[...(parts.footnotes ?? []), ...(parts.endnotes ?? [])].map((note) => note.id),
		...specialNoteIds(model, 'footnote'),
		...Object.values(reservedIds ?? {}).flatMap((ids) => [...(ids ?? [])]),
	]);
	const newId = () => {
		const id = sharedNoteId(used);
		used.add(id);
		return id;
	};
	const plan = planNoteConversion(
		parts,
		selection,
		model,
		reservedIds,
		isSharedDocument(view.state) ? newId : undefined,
	);
	if (!plan.moved.size) return plan;
	const tr = view.state.tr;
	view.state.doc.descendants((node, pos) => {
		if (node.type !== schema.nodes.noteReference) return true;
		const run = inlineNodeRun(node);
		const next = run && retargetNoteReference(run, plan, model);
		if (next && next !== run) {
			const [replacement] = runToInlineNodes(next, schema);
			if (replacement) tr.setNodeMarkup(pos, undefined, replacement.attrs);
		}
		return false;
	});
	view.dispatch(tr.step(new NotePartsStep(notePartsJson(plan))).scrollIntoView());
	return plan;
}

/** Keeps note reference numbers in document order, as Word renumbers notes after every change. */
export function noteNumberingPlugin(): Plugin {
	return new Plugin({
		appendTransaction(transactions, _oldState, state) {
			if (!transactions.some((transaction) => transaction.docChanged)) return null;
			const counters: Record<string, number> = { footnote: 0, endnote: 0 };
			const formats: Record<NoteKind, string> = {
				footnote: state.doc.attrs.footnoteNumFmt ?? 'decimal',
				endnote: state.doc.attrs.endnoteNumFmt ?? 'lowerRoman',
			};
			const tr = state.tr;
			state.doc.descendants((node, pos) => {
				if (node.type !== schema.nodes.noteReference) return true;
				if (typeof node.attrs.customMark === 'string') return false;
				// The number and label are set as attributes, so the reference is not replaced: a
				// bookmark around it (a cross-reference's `_Ref` target) stays in place.
				const kind = node.attrs.kind as NoteKind;
				const number = (counters[kind] ?? 0) + 1;
				counters[kind] = number;
				const label = formatNoteNumber(number, formats[kind]);
				if (node.attrs.number !== number) tr.setNodeAttribute(pos, 'number', number);
				if (node.attrs.label !== label) tr.setNodeAttribute(pos, 'label', label);
				return false;
			});
			return tr.docChanged ? tr.setMeta(DERIVED_TRANSACTION_META, true) : null;
		},
	});
}
