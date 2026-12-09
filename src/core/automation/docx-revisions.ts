import type { DocumentModel } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { acceptAllRevisions, acceptRevision, listRevisions } from '../docx/revision-commands';

/** Ids of a document's tracked changes, or of those by `author`. */
const revisionIds = (model: DocumentModel, author?: string) =>
	new Set(
		listRevisions(model)
			.filter((entry) => author === undefined || entry.author === author)
			.map((entry) => entry.id),
	);

/**
 * Accepts the tracked changes of a document, or only those by `author`, as Word's Accept All
 * Changes (Shown) does: insertions, deletions, moves, formatting, table and section changes, in
 * the body, headers, footers, notes and text boxes. A change that cannot be accepted (a tracked
 * paragraph mark at the end of a story) stays tracked, with a warning. Whether the document
 * records new changes is left as it is.
 */
export async function acceptDocxRevisions(
	bytes: Uint8Array,
	{ author }: { author?: string | undefined } = {},
) {
	const loaded = await loadDocx(bytes);
	const { model } = loaded;
	const warnings = [...model.warnings];
	const selected = revisionIds(model, author);
	let next = model;
	try {
		next = acceptAllRevisions(model, author === undefined ? {} : { authors: [author] });
	} catch {
		// One change that cannot be accepted stops the batch: accept the others one by one.
		for (const id of [...selected].reverse()) {
			if (!revisionIds(next).has(id)) continue;
			try {
				next = acceptRevision(next, id);
			} catch {
				// Kept tracked; counted below.
			}
		}
	}
	const left = revisionIds(next);
	const kept = [...selected].filter((id) => left.has(id)).length;
	if (kept) warnings.push(`${kept} tracked change(s) could not be accepted and are still tracked.`);
	return {
		bytes: await loaded.save(next),
		accepted: selected.size - kept,
		remaining: left.size,
		warnings,
	};
}

/**
 * Turns Track Changes (`w:trackRevisions` in the document settings) on or off. The tracked changes
 * already in the document stay as they are.
 */
export async function setDocxTrackChanges(bytes: Uint8Array, enabled: boolean) {
	const loaded = await loadDocx(bytes);
	const { model } = loaded;
	const was = Boolean(model.trackChanges);
	model.trackChanges = enabled;
	return { bytes: await loaded.save(), changed: was !== enabled, warnings: model.warnings };
}
