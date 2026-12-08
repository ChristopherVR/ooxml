// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Section and table property changes as `listRevisions` entries, and resolving one.
import type { Block, DocumentModel } from './model';
import type { RevisionEntry } from './revision-commands';
import { documentRevisionBlockLists } from './document-paragraphs';
import {
	resolveSectionPropertyRevision,
	resolveTablePropertyRevisions,
} from './property-revisions';

/** The id of the last paragraph of a body block: where its section's change is listed. */
function lastParagraphId(block: Block | undefined): string | undefined {
	if (!block) return undefined;
	if (block.type === 'paragraph') return block.id;
	return block.rows.at(-1)?.at(-1)?.paragraphs.at(-1)?.id;
}

/** Section property changes, keyed by the last paragraph of the section. */
export function sectionEntries(model: DocumentModel): Map<string, RevisionEntry> {
	const entries = new Map<string, RevisionEntry>();
	model.sections?.forEach((section, index) => {
		const revision = section.formatRevision;
		const block = model.blocks.find((item) => item.id === section.endsAtBlockId);
		const paragraphId = lastParagraphId(block ?? model.blocks.at(-1));
		if (revision && paragraphId)
			entries.set(paragraphId, {
				...revision,
				kind: 'sectionChange',
				paragraphId,
				section: { index },
			});
	});
	return entries;
}

/** Resolves a table's property changes or a section's property change. */
export function resolveProperties(
	model: DocumentModel,
	entry: RevisionEntry,
	mode: 'accept' | 'reject',
): DocumentModel {
	const next = structuredClone(model);
	if (entry.section) {
		const section = next.sections?.[entry.section.index];
		if (section) resolveSectionPropertyRevision(section, mode);
		return next;
	}
	for (const blocks of documentRevisionBlockLists(next))
		for (const block of blocks)
			if (block.type === 'table' && block.id === entry.table?.tableId) {
				resolveTablePropertyRevisions(block, mode);
				return next;
			}
	throw new Error(`No table property revision with id ${entry.id} was found.`);
}
