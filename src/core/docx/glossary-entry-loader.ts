// Apart from the glossary reader, which the entries that never insert a building block have too.
import type { GlossaryEntry } from './glossary-document';
import type { GlossaryEntryContent } from './glossary-entry-content';
import type { DocumentModel } from './model';

/**
 * `entry` of the document `loaded` was read from, with its pictures, link targets, notes and
 * comments, for one that is `partial` without them.
 */
export async function readGlossaryEntryContent(
	loaded: DocumentModel,
	entry: GlossaryEntry,
): Promise<GlossaryEntryContent | undefined> {
	if (!entry.loaded) return undefined;
	const { readGlossaryEntry } = await import('./glossary-entry-content');
	return readGlossaryEntry(loaded, entry);
}
