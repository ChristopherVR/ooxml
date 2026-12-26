/**
 * The table styles that tables copied in another file use.
 *
 * A table names its style by GUID in `ppt/tableStyles.xml`, a part of the whole deck. Unlike the parts
 * of an element, a style is shared by every table that names it, so it is added to the open package at
 * once, where the save keeps it, and handed to the host, which draws tables by its own map of styles.
 *
 * @module core/carried/table-styles
 */
import type JSZip from 'jszip';
import { createOfficeGuid } from '../../../crypto/uuid';
import { relativePartTarget } from '../../../opc/clone-part-graph';
import { ensureRelationship } from '../../../opc/package';
import { parseRelationships, relationshipsPartFor } from '../../../opc/relationships';
import { PRESENTATION_PART, presentationPart, type PartReader } from '../builders/sdk/deck-import';
import {
	addTableStyles,
	isTableStyles,
	StyleSheet,
	TABLE_STYLES_PART,
} from '../builders/sdk/table-style-sheet';
import { normalizeTableStyleGuid } from '../core/runtime/table-style-entry-parse';
import { canonicalJson } from '../core/runtime/table-style-xml-helpers';
import type {
	ParsedTableStyleEntry,
	ParsedTableStyleMap,
	PptxElement,
	TablePptxElement,
	XmlObject,
} from '../types';
import type { ElementCopySource } from './copy-source';
import type { LeftOutReason } from './detach';

const RELATIONSHIP_TYPE =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles';

/** Where the presentation in `zip` says that its table styles are. */
async function stylesPart(zip: PartReader): Promise<string | undefined> {
	const xml = await zip.file(relationshipsPartFor(PRESENTATION_PART))?.async('string');
	return presentationPart(parseRelationships(xml), isTableStyles);
}

/** The styles as the host has them, which can have been edited since the file was opened. */
export interface HostTableStyles {
	/** Of the file the elements were copied in, as they were then. */
	readonly source?: ParsedTableStyleMap | undefined;
	/** Of the open file. */
	readonly own?: ParsedTableStyleMap | undefined;
}

export interface TableStyleDeck {
	readonly zip: JSZip;
	/** The styles as they were read when the file was opened. */
	readonly loaded: ParsedTableStyleMap | undefined;
	/** Read the styles from the package again. */
	read(): Promise<ParsedTableStyleMap | undefined>;
	pictureUrl(part: string): Promise<string | undefined>;
}

function* tablesOf(elements: readonly PptxElement[]): Generator<TablePptxElement> {
	for (const element of elements) {
		if (element.type === 'group') yield* tablesOf(element.children);
		else if (element.type === 'table' && element.tableData?.tableStyleId) yield element;
	}
}

const styleOf = (table: TablePptxElement): string =>
	normalizeTableStyleGuid(table.tableData!.tableStyleId!);

/** What an entry says, whichever deck it is in: not its id, nor where its pictures are. */
const describe = (entry: ParsedTableStyleEntry | undefined): string =>
	canonicalJson(
		entry && {
			...Object.fromEntries(
				Object.entries(entry).map(([key, value]: [string, unknown]) => {
					const image = (value as { image?: object } | undefined)?.image;
					return [
						key,
						image
							? { ...(value as object), image: { ...image, path: undefined, data: undefined } }
							: value,
					];
				}),
			),
			styleId: undefined,
		},
	);

/** Name another style in the markup the table was read from: the save takes a new id for an edit. */
function renameMarkup(value: unknown, id: string): void {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return;
	for (const [key, child] of Object.entries(value)) {
		if (key !== 'a:tableStyleId') renameMarkup(child, id);
		else if (typeof child === 'object' && child !== null) (child as XmlObject)['#text'] = id;
		else (value as XmlObject)[key] = id;
	}
}

/** Pictures of the open deck instead of the other one's, whose URLs end with it. */
async function ownPictures(
	entry: ParsedTableStyleEntry,
	id: string,
	deck: TableStyleDeck,
	partOf: (path: string) => string | undefined,
): Promise<ParsedTableStyleEntry> {
	const own: Record<string, unknown> = { ...entry, styleId: id };
	for (const [key, value] of Object.entries(own)) {
		const fill = value as { image?: { path?: string } } | undefined;
		const path = fill?.image?.path;
		const part = path && partOf(path);
		if (!part || !deck.zip.file(part)) continue;
		const data = await deck.pictureUrl(part);
		own[key] = { ...fill, image: { ...fill!.image, path: part, data } };
	}
	return own as unknown as ParsedTableStyleEntry;
}

/**
 * Bring the styles that the tables among `elements` use into `deck`, and make the tables, which are
 * changed in place, name them there. A style of the deck is never changed: when it has another one
 * under the same GUID, the style that comes gets a new one. Returns the entries the host's map lacks.
 */
export async function adoptTableStyles(
	elements: readonly PptxElement[],
	source: ElementCopySource,
	deck: TableStyleDeck,
	report: Set<LeftOutReason>,
	{ source: theirs = source.tableStyles, own = deck.loaded }: HostTableStyles = {},
): Promise<ParsedTableStyleMap | undefined> {
	const tables = [...tablesOf(elements)];
	// A style the host does not know, such as one it deleted, is not drawn there either.
	const guids = new Set(tables.map(styleOf).filter((id) => theirs?.[id]));
	if (guids.size === 0) return undefined;

	const files: PartReader = {
		file: (name) => (Object.hasOwn(source.files, name) ? source.files[name]! : null),
	};
	let from = await StyleSheet.read(files, (await stylesPart(files)) ?? TABLE_STYLES_PART);
	const related = await stylesPart(deck.zip);
	const existing = await StyleSheet.read(deck.zip, related ?? TABLE_STYLES_PART);
	const sheet = existing ?? StyleSheet.empty(deck.zip);
	// The markup of a Strict file is not that of a Transitional one: its styles are written from their
	// entries.
	if (from?.root.namespaceURI !== sheet.root.namespaceURI) from = undefined;
	const isEdited = (guid: string): boolean =>
		describe(theirs![guid]) !== describe(source.tableStyles?.[guid]);
	// By what they say in the packages, unless one was edited since. A style that the open deck deleted
	// is still in its package.
	const alike = (guid: string, id: string): boolean =>
		own?.[id] !== undefined &&
		((!isEdited(guid) && describe(own[id]) === describe(deck.loaded?.[id])) ||
			describe(theirs![guid]) === describe(own[id]));
	const copies = new Map<string, string>();
	const { added, renamed } = from
		? await addTableStyles(from, sheet, deck.zip, guids, copies, { alike })
		: { added: new Map<string, string>(), renamed: new Map<string, string>() };
	// Made in the viewer and not saved yet: the save writes such a style from its entry.
	for (const guid of guids) {
		if (from?.get(guid)) continue;
		const text = describe(theirs![guid]);
		const same = [guid, ...Object.keys(own ?? {})].find((id) => describe(own?.[id]) === text);
		const isFree = !own?.[guid] && !sheet.get(guid);
		const id = same ?? (isFree ? guid : normalizeTableStyleGuid(createOfficeGuid()));
		if (id !== guid) renamed.set(guid, id);
		if (same) continue;
		added.set(guid, id);
		if (/"image":/u.test(text)) report.add('tableStyle');
	}
	if (added.size > 0) {
		if (!existing) await sheet.save(deck.zip);
		if (!related)
			await ensureRelationship(
				deck.zip,
				relationshipsPartFor(PRESENTATION_PART),
				RELATIONSHIP_TYPE,
				relativePartTarget(PRESENTATION_PART, sheet.part),
			);
	}

	for (const table of tables) {
		const id = renamed.get(styleOf(table));
		if (!id) continue;
		table.tableData = { ...table.tableData!, tableStyleId: id };
		renameMarkup(table.rawXml, id);
	}
	if (added.size === 0) return undefined;
	const read = (await deck.read()) ?? {};
	const entries: ParsedTableStyleMap = {};
	for (const [guid, id] of added) {
		const entry = (isEdited(guid) ? undefined : read[id]) ?? theirs![guid];
		if (entry)
			entries[id] = await ownPictures(entry, id, deck, (path) =>
				entry === read[id] ? path : copies.get(path),
			);
	}
	return entries;
}
