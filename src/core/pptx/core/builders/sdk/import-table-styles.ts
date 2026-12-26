/**
 * The custom table styles of slides brought into another deck.
 *
 * A table names its style by GUID in `ppt/tableStyles.xml`, a part of the whole deck. The styles the
 * imported slides use are added to it. A style the deck has already is never changed: when the same
 * GUID means something else there, the imported tables get the style under a GUID of its own.
 */
import type JSZip from 'jszip';
import { createOfficeGuid } from '../../../../crypto/uuid';
import { equalByteSlices } from '../../../../opc/byte-equality';
import { allocatePartName, relativePartTarget } from '../../../../opc/clone-part-graph';
import { contentTypeForPart, parseContentTypes } from '../../../../opc/content-types';
import { ensureContentTypeOverride } from '../../../../opc/package';
import {
	buildRelationshipsXml,
	nextRelationshipId,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from '../../../../opc/relationships';
import { buildXml, elements, parseXml, type XmlElement } from '../../../../xml/index';
import { DEFAULT_POWERPOINT_TABLE_STYLE_ID } from '../../core/runtime/table-style-defaults';
import { normalizeTableStyleGuid } from '../../core/runtime/table-style-entry-parse';
import { presentationPart, readDocument, type DeckImport } from './deck-import';

const TABLE_STYLES_PART = 'ppt/tableStyles.xml';
const TABLE_STYLES_TYPE =
	'application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml';
/** A `a:tableStyleId` element, up to and after its GUID. */
const STYLE_ID =
	/(<(?:[\w.-]{1,64}:)?tableStyleId(?:\s[^<>]{0,256})?>\s{0,64})(\{?[0-9A-Fa-f-]{36}\}?)(?=\s{0,64}<\/)/gu;

const isRelationshipAttribute = ({ namespaceURI }: Attr) =>
	/\/officeDocument(?:\/2006)?\/relationships$/u.test(namespaceURI ?? '');

/** A table style part with the relationships of its pictures. */
class StyleSheet {
	readonly #styles = new Map<string, XmlElement>();

	private constructor(
		readonly zip: JSZip,
		readonly part: string,
		readonly root: XmlElement,
		readonly relationships: Map<string, Relationship>,
	) {
		for (const style of elements(root)) {
			const id = style.localName === 'tblStyle' && style.getAttribute('styleId');
			if (id) this.#styles.set(normalizeTableStyleGuid(id), style);
		}
	}

	static async read(zip: JSZip, part: string | undefined): Promise<StyleSheet | undefined> {
		const document = await readDocument(zip, part);
		if (!part || !document) return undefined;
		const relationships = await zip.file(relationshipsPartFor(part))?.async('string');
		return new StyleSheet(zip, part, document.documentElement, parseRelationships(relationships));
	}

	/** An empty sheet for `zip`, with the markup of `like`. */
	static empty(zip: JSZip, like: StyleSheet): StyleSheet {
		const root = parseXml(
			`<a:tblStyleLst xmlns:a="${like.root.namespaceURI ?? ''}" def="${DEFAULT_POWERPOINT_TABLE_STYLE_ID}"/>`,
		).documentElement;
		return new StyleSheet(zip, TABLE_STYLES_PART, root, new Map());
	}

	get(id: string): XmlElement | undefined {
		return this.#styles.get(id);
	}

	entries(): IterableIterator<[string, XmlElement]> {
		return this.#styles.entries();
	}

	add(id: string, style: XmlElement): void {
		style.setAttribute('styleId', id);
		this.root.appendChild(style);
		this.#styles.set(id, style);
	}

	save(): void {
		this.zip.file(this.part, buildXml(this.root.ownerDocument!));
		if (this.relationships.size > 0)
			this.zip.file(relationshipsPartFor(this.part), buildRelationshipsXml(this.relationships));
	}
}

/** What a style says apart from its GUID, and the relationship ids it names in their order. */
function describe(style: XmlElement): { text: string; ids: string[] } {
	const ids: string[] = [];
	const visit = (node: XmlElement): unknown => {
		const attributes = Array.from(node.attributes)
			.filter(
				({ name }) =>
					name !== 'xmlns' && !name.startsWith('xmlns:') && !(node === style && name === 'styleId'),
			)
			.sort((a, b) => (a.name < b.name ? -1 : 1));
		return [
			node.localName,
			attributes.map((attribute) => {
				if (!isRelationshipAttribute(attribute)) return [attribute.name, attribute.value];
				ids.push(attribute.value);
				return [attribute.localName, ''];
			}),
			elements(node).map(visit),
		];
	};
	return { text: JSON.stringify(visit(style)), ids };
}

async function samePicture(
	[sheet, id]: [StyleSheet, string],
	[other, otherId]: [StyleSheet, string],
): Promise<boolean> {
	const [a, b] = [sheet.relationships.get(id), other.relationships.get(otherId)];
	if (!a || !b || a.mode !== b.mode) return a === b;
	if (a.mode === 'External') return a.target === b.target;
	const [left, right] = await Promise.all([
		sheet.zip.file(resolvePartPath(sheet.part, a.target))?.async('uint8array'),
		other.zip.file(resolvePartPath(other.part, b.target))?.async('uint8array'),
	]);
	return !!left && !!right && equalByteSlices(left, right);
}

async function sameStyle(
	sheet: StyleSheet,
	style: XmlElement,
	other: StyleSheet,
	otherStyle: XmlElement,
): Promise<boolean> {
	const [a, b] = [describe(style), describe(otherStyle)];
	if (a.text !== b.text) return false;
	for (const [index, id] of a.ids.entries())
		if (!(await samePicture([sheet, id], [other, b.ids[index]!]))) return false;
	return true;
}

/** Bring what a copied style names along, and name it by ids of its new sheet. */
async function takePictures(
	style: XmlElement,
	from: StyleSheet,
	to: StyleSheet,
	copies: Map<string, string>,
): Promise<void> {
	const nodes = [style, ...(Array.from(style.getElementsByTagName('*')) as XmlElement[])];
	for (const attribute of nodes.flatMap((node) =>
		Array.from(node.attributes).filter(isRelationshipAttribute),
	)) {
		const relationship = from.relationships.get(attribute.value);
		if (!relationship) continue;
		let { target } = relationship;
		if (relationship.mode !== 'External') {
			const part = resolvePartPath(from.part, target);
			let copy = copies.get(part);
			if (!copy) {
				const bytes = await from.zip.file(part)?.async('uint8array');
				if (!bytes) throw new Error(`Cannot clone missing package part: ${part}`);
				copy = allocatePartName(new Set(Object.keys(to.zip.files)), part);
				copies.set(part, copy);
				to.zip.file(copy, bytes);
				const types = parseContentTypes(
					await from.zip.file('[Content_Types].xml')?.async('string'),
				);
				const type = contentTypeForPart(types, part);
				if (type) await ensureContentTypeOverride(to.zip, copy, type);
			}
			target = relativePartTarget(to.part, copy);
		}
		const id = nextRelationshipId(new Set(to.relationships.keys()));
		to.relationships.set(id, { ...relationship, id, target });
		attribute.value = id;
	}
}

/**
 * Add the table styles the imported parts use. With `keepOwn`, for slides that take the theme of the
 * deck, a style of the deck stands for the one with the same GUID. Returns the part they are in when
 * any was added.
 */
export async function importTableStyles(
	deck: DeckImport,
	keepOwn: boolean,
): Promise<string | undefined> {
	const { zip, sourceZip } = deck;
	const isTableStyles = (type: string) => type.endsWith('/tableStyles');
	const source = await StyleSheet.read(sourceZip, presentationPart(deck.sourceRels, isTableStyles));
	if (!source) return undefined;

	const users = new Map<string, Set<string>>();
	for (const part of deck.imported.values()) {
		if (!part.endsWith('.xml')) continue;
		const xml = (await zip.file(part)?.async('string')) ?? '';
		for (const [, , id] of xml.matchAll(STYLE_ID)) {
			const guid = normalizeTableStyleGuid(id!);
			if (source.get(guid)) users.set(guid, (users.get(guid) ?? new Set()).add(part));
		}
	}
	if (users.size === 0) return undefined;

	const related = presentationPart(deck.destinationRels, isTableStyles);
	const existing = await StyleSheet.read(zip, related ?? TABLE_STYLES_PART);
	const sheet = existing ?? StyleSheet.empty(zip, source);
	const copies = new Map(deck.imported);
	const renamed = new Map<string, string>();
	let added = false;
	for (const guid of users.keys()) {
		const style = source.get(guid)!;
		const own = sheet.get(guid);
		if (own && (keepOwn || (await sameStyle(source, style, sheet, own)))) continue;
		let id = guid;
		if (own) {
			// An earlier import can have brought this very style under another GUID.
			const twin = await findTwin(source, style, sheet);
			id = twin ?? normalizeTableStyleGuid(createOfficeGuid());
			renamed.set(guid, id);
			if (twin) continue;
		}
		const copy = sheet.root.ownerDocument!.importNode(style, true) as XmlElement;
		await takePictures(copy, source, sheet, copies);
		sheet.add(id, copy);
		added = true;
	}
	for (const part of new Set([...renamed.keys()].flatMap((guid) => [...users.get(guid)!]))) {
		const xml = await zip.file(part)!.async('string');
		zip.file(
			part,
			xml.replace(
				STYLE_ID,
				(_, before: string, id: string) =>
					before + (renamed.get(normalizeTableStyleGuid(id)) ?? id),
			),
		);
	}
	if (!added) return undefined;
	sheet.save();
	if (!related) deck.relate(sheet.part, 'tableStyles');
	await ensureContentTypeOverride(zip, sheet.part, TABLE_STYLES_TYPE);
	return sheet.part;
}

async function findTwin(
	source: StyleSheet,
	style: XmlElement,
	sheet: StyleSheet,
): Promise<string | undefined> {
	for (const [id, candidate] of sheet.entries())
		if (await sameStyle(source, style, sheet, candidate)) return id;
	return undefined;
}
