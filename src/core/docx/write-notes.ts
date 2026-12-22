// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Writes edited footnote/endnote text back into word/footnotes.xml and word/endnotes.xml, one
// note element at a time. Unedited notes and the separator notes stay byte-identical.
import type { BlockCopies } from './block-copies';
import type JSZip from 'jszip';
import { relatedDocumentPart } from './package-parts';
import type { DocumentModel, Note, PendingMediaPart } from './model';
import { allocatorForPart, writeNewRelationships } from './part-relationships';
import type { DocPrIdAllocator } from './docpr-ids';
import { keepUntouchedMarkup } from './save-part-splice';
import { splitMovedRanges } from './split-moved-ranges';
import { copyMovedNote, movedNoteSources } from './write-moved-notes';
import { buildXml, children, getW, parseXml } from './xml';
import { applyBlocks } from './write';
import { bookmarkIds } from './write-bookmark-anchors';
import { annotationIdAllocator } from './annotation-ids';
import { ensureContentTypeOverride, ensureDocumentRelationship } from './zip-parts';

const PARTS = {
	footnote: { part: 'word/footnotes.xml', key: 'footnotes' },
	endnote: { part: 'word/endnotes.xml', key: 'endnotes' },
} as const;
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A notes part holding only Word's separator and continuation separator notes. */
function emptyNotesPart(kind: keyof typeof PARTS): string {
	const tag = `w:${kind}`;
	const separator = (type: string, id: string, mark: string) =>
		`<${tag} w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:${mark}/></w:r></w:p></${tag}>`;
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${kind}s xmlns:w="${WORD_NS}">${separator('separator', '-1', 'separator')}${separator('continuationSeparator', '0', 'continuationSeparator')}</w:${kind}s>`;
}

/** Creates the notes part, its relationship and content type the first time a note is added. */
async function createNotesPart(
	zip: JSZip,
	kind: keyof typeof PARTS,
	part: string,
): Promise<string> {
	await ensureContentTypeOverride(
		zip,
		part,
		`application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml`,
	);
	if (part === PARTS[kind].part)
		await ensureDocumentRelationship(zip, `${RELATIONSHIPS}/${kind}s`, `${kind}s.xml`);
	return emptyNotesPart(kind);
}

export async function applyNoteEdits(
	zip: JSZip,
	model: DocumentModel,
	base: DocumentModel,
	pendingMedia?: ReadonlyMap<string, PendingMediaPart>,
	docPrIds?: DocPrIdAllocator,
	copies?: BlockCopies,
): Promise<void> {
	const contentWidthTwips = Math.round(
		(model.page.width - model.page.marginLeft - model.page.marginRight) * 15,
	);
	const sources = await movedNoteSources(zip, model, base);
	for (const [kind, { part: fallback, key }] of Object.entries(PARTS) as [
		keyof typeof PARTS,
		(typeof PARTS)[keyof typeof PARTS],
	][]) {
		const baseNotes = new Map<string, Note>((base[key] ?? []).map((note) => [note.id, note]));
		const retained = new Set((model[key] ?? []).map((note) => note.id));
		const removed = model[key] ? [...baseNotes.keys()].filter((id) => !retained.has(id)) : [];
		const edited = (model[key] ?? []).filter((note) => {
			const original = baseNotes.get(note.id);
			return !original || JSON.stringify(original.blocks) !== JSON.stringify(note.blocks);
		});
		const separators = kind === 'footnote' ? model.footnoteSeparators : undefined;
		const baseSeparators = kind === 'footnote' ? base.footnoteSeparators : undefined;
		const editedSeparators = (['separator', 'continuationSeparator'] as const).filter(
			(type) =>
				separators?.[type] &&
				JSON.stringify(separators[type]!.blocks) !== JSON.stringify(baseSeparators?.[type]?.blocks),
		);
		if (!edited.length && !removed.length && !editedSeparators.length) continue;
		const part = await relatedDocumentPart(zip, `${kind}s`, fallback);
		const file = zip.file(part);
		const source = file ? await file.async('string') : await createNotesPart(zip, kind, part);
		const doc = parseXml(source);
		const elements = new Map(
			children(doc.documentElement, kind).map((element) => [getW(element, 'id'), element]),
		);
		for (const id of removed) {
			const element = elements.get(id);
			if (element && (!getW(element, 'type') || getW(element, 'type') === 'normal'))
				doc.documentElement.removeChild(element);
		}
		const allocator = await allocatorForPart(zip, part, doc, docPrIds);
		for (const type of editedSeparators) {
			const separator = separators![type]!;
			let element = children(doc.documentElement, kind).find((node) => getW(node, 'type') === type);
			if (!element) {
				element = doc.createElementNS(WORD_NS, `w:${kind}`);
				element.setAttributeNS(WORD_NS, 'w:id', separator.id);
				element.setAttributeNS(WORD_NS, 'w:type', type);
				doc.documentElement.appendChild(element);
			}
			applyBlocks(
				doc,
				element,
				separator.blocks,
				baseSeparators?.[type]?.blocks ?? [],
				allocator,
				contentWidthTwips,
				null,
				undefined,
				model.paragraphStyles,
			);
		}
		const readBookmarks = () =>
			bookmarkIds(
				doc,
				annotationIdAllocator(
					doc,
					edited.flatMap((note) => note.blocks),
				),
			);
		// Read once: a part can hold thousands of new notes.
		let bookmarks = readBookmarks();
		for (const note of edited) {
			let element = elements.get(note.id);
			const original = baseNotes.get(note.id);
			if (original && !element)
				throw new Error(`${kind} ${note.id} is missing from ${part}; it was not saved.`);
			// A new note never takes over a separator or continuation notice that has its id: its
			// type would hide the note on reopening.
			const type = element && getW(element, 'type');
			if (!original && type && type !== 'normal')
				throw new Error(
					`${kind} ${note.id} is the id of the ${type} in ${part}; it was not saved.`,
				);
			let moved: ReturnType<typeof copyMovedNote>;
			if (!element) {
				element = doc.createElementNS(WORD_NS, `w:${kind}`);
				element.setAttributeNS(WORD_NS, 'w:id', note.id);
				doc.documentElement.appendChild(element);
				moved = copyMovedNote(sources, kind, note, element, allocator, model);
			}
			const blocks = moved?.blocks ?? note.blocks;
			// The copied markup brings bookmarks of its own.
			if (moved) bookmarks = readBookmarks();
			const before = moved?.base ?? original?.blocks;
			if (before) splitMovedRanges(element, before, blocks);
			applyBlocks(
				doc,
				element,
				blocks,
				before ?? [],
				allocator,
				contentWidthTwips,
				null,
				copies,
				model.paragraphStyles,
				{
					blocks,
					original: before ?? [],
					documentMaxId: -1,
					bookmarkIds: bookmarks,
				},
			);
		}
		zip.file(part, keepUntouchedMarkup(source, buildXml(doc)));
		await writeNewRelationships(zip, part, allocator.newRelationships, pendingMedia);
	}
}
