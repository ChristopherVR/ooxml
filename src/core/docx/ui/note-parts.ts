import type { DocumentModel, Note } from '../model';
import { createDocument } from '../model';
import {
	acceptAllRevisions,
	listRevisions,
	rejectAllRevisions,
	type RevisionFilter,
} from '../revision-commands';
import type { Node } from 'prosemirror-model';
import { ListAttrStep } from './list-step';
import { parseNoteParts, type NoteParts } from './note-data';
import { inlineNodeRun } from './run-adapter';

/** Note content is document state, separate from the body and its reference nodes. */
export function notePartsJson(model: NoteParts): string {
	return JSON.stringify({
		...(model.footnotes ? { footnotes: model.footnotes } : {}),
		...(model.endnotes ? { endnotes: model.endnotes } : {}),
	});
}

export function restoreNoteParts(value: unknown, prior: NoteParts): NoteParts {
	return typeof value === 'string' ? parseNoteParts(value) : prior;
}

/** Sets the notes. */
export class NotePartsStep extends ListAttrStep {
	constructor(value: unknown, base?: unknown, own?: ReadonlySet<string>) {
		super('noteParts', value, base, own);
	}
}

function notesModel(doc: Node): DocumentModel {
	return { ...createDocument(), blocks: [], ...restoreNoteParts(doc.attrs.noteParts, {}) };
}

export function hasNoteRevisions(doc: Node): boolean {
	return listRevisions(notesModel(doc)).length > 0;
}

function references(doc: Node): Set<string> {
	const ids = new Set<string>();
	doc.descendants((node) => {
		if (!node.isInline) return;
		const reference = inlineNodeRun(node)?.noteReference;
		if (reference) ids.add(`${reference.kind}:${reference.id}`);
	});
	return ids;
}

/** Puts those of `notes` (`footnotes:id` and their JSON) back that the text of `doc` refers to. */
export function restoreReferencedNotes(
	doc: Node,
	notes: ReadonlyMap<string, string>,
): NotePartsStep | undefined {
	const parts = { ...restoreNoteParts(doc.attrs.noteParts, {}) };
	const used = references(doc);
	let changed = false;
	for (const [name, json] of notes) {
		const [key, id] = name.split(/:(.*)/s) as ['footnotes' | 'endnotes', string];
		const list = parts[key] ?? [];
		if (!used.has(`${key.slice(0, -1)}:${id}`) || list.some((note) => note.id === id)) continue;
		parts[key] = [...list, JSON.parse(json) as Note];
		changed = true;
	}
	return changed ? new NotePartsStep(notePartsJson(parts)) : undefined;
}

/** Resolve before dispatch so a failed note restoration cannot partially resolve the body. */
export function resolveNoteRevisions(
	doc: Node,
	resolvedBody: Node,
	mode: 'accept' | 'reject',
	filter: RevisionFilter = {},
): NotePartsStep | undefined {
	const model = notesModel(doc);
	const before = references(doc);
	const after = references(resolvedBody);
	for (const [key, kind] of [
		['footnotes', 'footnote'],
		['endnotes', 'endnote'],
	] as const) {
		if (model[key])
			model[key] = model[key].filter(
				(note) => !before.has(`${kind}:${note.id}`) || after.has(`${kind}:${note.id}`),
			);
	}
	const next = (mode === 'accept' ? acceptAllRevisions : rejectAllRevisions)(model, filter);
	const value = notePartsJson(next);
	return value !== notePartsJson(notesModel(doc)) ? new NotePartsStep(value) : undefined;
}
