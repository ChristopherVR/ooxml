// A footnote or endnote that Convert Notes moved to the other part (`Note.movedFrom`), taken from
// the part the file was read with: charts, shapes, text boxes, floating pictures and `w:altChunk`
// are kept only there, so the note's element is copied as written, with the relationships its XML
// names.
import type JSZip from 'jszip';
import { cloneSourceElement } from './block-copies';
import { declareIgnorableExtension } from './ligatures';
import type { Block, DocumentModel, Note } from './model';
import { mapNoteBlocks, noteStyleIn, type NoteKind } from './note-convert';
import { parseRelationships, relatedDocumentPart } from './package-parts';
import { relationshipsPartFor, resolvePartTarget } from './part-relationships';
import type { RelationshipAllocator } from './relationship-allocator';
import {
	children,
	getW,
	isElement,
	makeW,
	parseXml,
	REL_NS,
	WORD_NS,
	type XmlElement,
} from './xml';

const XMLNS = 'http://www.w3.org/2000/xmlns/';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const OFFICE = 'urn:schemas-microsoft-com:office:office';
const KEYS = { footnote: 'footnotes', endnote: 'endnotes' } as const;

interface SourcePart {
	part: string;
	elements: Map<string, XmlElement>;
	notes: Map<string, Note>;
	relationships: ReturnType<typeof parseRelationships>;
}
export type MovedNoteSources = Partial<Record<NoteKind, SourcePart>>;

/** The parts moved notes come from, read before any note is written. */
export async function movedNoteSources(
	zip: JSZip,
	model: DocumentModel,
	base: DocumentModel,
): Promise<MovedNoteSources> {
	const sources: MovedNoteSources = {};
	const moved = [...(model.footnotes ?? []), ...(model.endnotes ?? [])];
	for (const kind of ['footnote', 'endnote'] as const) {
		if (!moved.some((note) => note.movedFrom?.kind === kind)) continue;
		const part = await relatedDocumentPart(zip, KEYS[kind], `word/${KEYS[kind]}.xml`);
		const xml = await zip.file(part)?.async('string');
		if (!xml) continue;
		sources[kind] = {
			part,
			elements: new Map(
				children(parseXml(xml).documentElement, kind).flatMap((element) => {
					const id = getW(element, 'id');
					return id ? [[id, element] as const] : [];
				}),
			),
			notes: new Map((base[KEYS[kind]] ?? []).map((note) => [note.id, note])),
			relationships: parseRelationships(
				await zip.file(relationshipsPartFor(part))?.async('string'),
			),
		};
	}
	return sources;
}

function inTextBox(node: XmlElement, stop: XmlElement): boolean {
	for (let parent = node.parentNode; parent && parent !== stop; parent = parent.parentNode)
		if (isElement(parent) && parent.localName === 'txbxContent') return true;
	return false;
}

/** The note's number mark and the note styles of `from`, as `to` writes them. */
function convertMarkup(note: XmlElement, from: NoteKind, to: NoteKind, model: DocumentModel): void {
	const restyle = (owner: XmlElement, properties: string, name: string, type: 'text' | 'mark') => {
		const parent = children(owner, properties)[0];
		const style = parent && children(parent, name)[0];
		const value = style && getW(style, 'val');
		if (style && value)
			style.setAttributeNS(WORD_NS, 'w:val', noteStyleIn(value, from, to, type, model) ?? value);
	};
	for (const paragraph of Array.from(note.getElementsByTagNameNS(WORD_NS, 'p')))
		if (!inTextBox(paragraph, note)) restyle(paragraph, 'pPr', 'pStyle', 'text');
	for (const mark of Array.from(note.getElementsByTagNameNS(WORD_NS, `${from}Ref`))) {
		const run = mark.parentNode;
		if (!run || !isElement(run) || inTextBox(mark, note)) continue;
		restyle(run, 'rPr', 'rStyle', 'mark');
		run.replaceChild(makeW(note.ownerDocument, `${to}Ref`), mark);
	}
}

/** The prefixes the source part declares, on `note` where its new part does not have them. */
function declarePrefixes(note: XmlElement, source: XmlElement): void {
	const doc = note.ownerDocument;
	const ignorable = new Set((source.getAttributeNS(MC, 'Ignorable') ?? '').split(/\s+/));
	ignorable.delete('');
	for (const prefix of ignorable) {
		const uri = source.lookupNamespaceURI(prefix);
		if (uri) declareIgnorableExtension(doc, uri, prefix);
	}
	for (const { namespaceURI, prefix, localName, value } of Array.from(source.attributes))
		if (
			namespaceURI === XMLNS &&
			prefix &&
			localName !== note.prefix &&
			doc.documentElement.lookupNamespaceURI(localName) !== value
		)
			note.setAttributeNS(XMLNS, `xmlns:${localName}`, value);
}

/** Gives every relationship the copy names an id of its new part. */
function copyRelationships(
	note: XmlElement,
	source: SourcePart,
	allocator: RelationshipAllocator,
): Map<string, string> {
	const ids = new Map<string, string>();
	for (const node of Array.from(note.getElementsByTagName('*')))
		for (const attribute of Array.from(node.attributes)) {
			if (
				attribute.namespaceURI !== REL_NS &&
				!(attribute.namespaceURI === OFFICE && attribute.localName === 'relid')
			)
				continue;
			const relationship = source.relationships.get(attribute.value);
			if (relationship && !ids.has(attribute.value))
				ids.set(
					attribute.value,
					allocator.addRelationship(
						relationship.type,
						relationship.mode === 'External'
							? { target: relationship.target }
							: { partName: resolvePartTarget(source.part, relationship.target) },
					),
				);
			// An id the source part does not declare must not name something else here.
			attribute.value = ids.get(attribute.value) ?? '';
		}
	return ids;
}

/** Drawings nest no deeper than this; a co-author's text can say anything. */
const MAX_DEPTH = 64;

/**
 * `value` with the relationship ids in it as `ids` gives them. Ink stays the object it is: the
 * save looks its part up by it.
 */
function withRelationshipIds<T>(value: T, ids: ReadonlyMap<string, string>, depth = 0): T {
	if (!value || typeof value !== 'object' || depth > MAX_DEPTH) return value;
	if (Array.isArray(value))
		return value.map((item) => withRelationshipIds<unknown>(item, ids, depth + 1)) as T;
	return Object.fromEntries(
		Object.entries(value).map(([key, item]: [string, unknown]) => [
			key,
			(key === 'relId' || key === 'relationshipId') && typeof item === 'string'
				? (ids.get(item) ?? item)
				: key === 'ink'
					? item
					: withRelationshipIds(item, ids, depth + 1),
		]),
	) as T;
}

/**
 * Fills the new element of a moved `note` with a copy of the note it was, and returns the blocks
 * that copy holds and the note's own, for the usual paragraph writer to compare. Undefined when
 * the file has no such note.
 */
export function copyMovedNote(
	sources: MovedNoteSources,
	kind: NoteKind,
	note: Note,
	element: XmlElement,
	allocator: RelationshipAllocator,
	model: DocumentModel,
): { base: Block[]; blocks: Block[] } | undefined {
	const { movedFrom } = note;
	const from = movedFrom?.kind;
	if (!movedFrom || (from !== 'footnote' && from !== 'endnote')) return undefined;
	const source = sources[from];
	const original = source?.notes.get(movedFrom.id);
	const written = source?.elements.get(movedFrom.id);
	if (!source || !original || !written) return undefined;
	const keep = (id: string) => id;
	const copy = cloneSourceElement(written, keep, allocator, keep);
	if (from !== kind) convertMarkup(copy, from, kind, model);
	const ids = copyRelationships(copy, source, allocator);
	declarePrefixes(element, written.ownerDocument.documentElement);
	for (const child of Array.from(copy.childNodes))
		element.appendChild(element.ownerDocument.importNode(child, true));
	return {
		base: withRelationshipIds(
			mapNoteBlocks(original, from, kind, String(movedFrom.as), model),
			ids,
		),
		blocks: withRelationshipIds(note.blocks, ids),
	};
}
