/**
 * `ppt/tableStyles.xml` as a sheet that styles of another deck can be added to, for imported slides
 * (`import-table-styles.ts`) and pasted elements (`carried/table-styles.ts`).
 *
 * A style that is there already is never changed: when the same GUID means something else, the new
 * one gets a GUID of its own.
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
import { readDocument, type PartReader } from './deck-import';

export const TABLE_STYLES_PART = 'ppt/tableStyles.xml';
const DRAWINGML = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const TABLE_STYLES_TYPE =
	'application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml';

/** Whether a presentation relationship of this type leads to the table styles. */
export const isTableStyles = (type: string): boolean => type.endsWith('/tableStyles');

const isRelationshipAttribute = ({ namespaceURI }: Attr) =>
	/\/officeDocument(?:\/2006)?\/relationships$/u.test(namespaceURI ?? '');

/** A table style part with the relationships of its pictures. */
export class StyleSheet {
	readonly #styles = new Map<string, XmlElement>();

	private constructor(
		readonly zip: PartReader,
		readonly part: string,
		readonly root: XmlElement,
		readonly relationships: Map<string, Relationship>,
	) {
		for (const style of elements(root)) {
			const id = style.localName === 'tblStyle' && style.getAttribute('styleId');
			if (id) this.#styles.set(normalizeTableStyleGuid(id), style);
		}
	}

	static async read(zip: PartReader, part: string | undefined): Promise<StyleSheet | undefined> {
		const document = await readDocument(zip, part);
		if (!part || !document) return undefined;
		const relationships = await zip.file(relationshipsPartFor(part))?.async('string');
		return new StyleSheet(zip, part, document.documentElement, parseRelationships(relationships));
	}

	/** An empty sheet for `zip`, with the markup of `like`. */
	static empty(zip: JSZip, like?: StyleSheet): StyleSheet {
		const root = parseXml(
			`<a:tblStyleLst xmlns:a="${like?.root.namespaceURI ?? DRAWINGML}" def="${DEFAULT_POWERPOINT_TABLE_STYLE_ID}"/>`,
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

	async save(zip: JSZip): Promise<void> {
		zip.file(this.part, buildXml(this.root.ownerDocument!));
		if (this.relationships.size > 0)
			zip.file(relationshipsPartFor(this.part), buildRelationshipsXml(this.relationships));
		await ensureContentTypeOverride(zip, this.part, TABLE_STYLES_TYPE);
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
	zip: JSZip,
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
				copy = allocatePartName(new Set(Object.keys(zip.files)), part);
				copies.set(part, copy);
				zip.file(copy, bytes);
				const types = parseContentTypes(
					await from.zip.file('[Content_Types].xml')?.async('string'),
				);
				const type = contentTypeForPart(types, part);
				if (type) await ensureContentTypeOverride(zip, copy, type);
			}
			target = relativePartTarget(to.part, copy);
		}
		const id = nextRelationshipId(new Set(to.relationships.keys()));
		to.relationships.set(id, { ...relationship, id, target });
		attribute.value = id;
	}
}

/** Whether a style of the sheet can stand for the one that comes; `own` is its id there. */
export type StandsFor = (guid: string, own: string) => boolean;

/**
 * Add the styles `guids` of `source` to `sheet`, which is in `zip`. One that is there already, by what
 * it says or because `keepOwn` lets the style with the same GUID stand for it, is not added again.
 * `alike` can refuse a style that the two parts have in common. Returns the ids that were `added`,
 * by their GUID in the source, and those that go by another id now.
 */
export async function addTableStyles(
	source: StyleSheet,
	sheet: StyleSheet,
	zip: JSZip,
	guids: Iterable<string>,
	copies: Map<string, string>,
	{ keepOwn, alike = () => true }: { keepOwn?: boolean; alike?: StandsFor | undefined } = {},
): Promise<{ added: Map<string, string>; renamed: Map<string, string> }> {
	const added = new Map<string, string>();
	const renamed = new Map<string, string>();
	for (const guid of guids) {
		const style = source.get(guid);
		if (!style) continue;
		const isSame = async (id: string, own: XmlElement): Promise<boolean> =>
			(await sameStyle(source, style, sheet, own)) && alike(guid, id);
		const own = sheet.get(guid);
		if (own && (keepOwn || (await isSame(guid, own)))) continue;
		let id = guid;
		if (own) {
			// An earlier import can have brought this very style under another GUID.
			let twin: string | undefined;
			for (const [other, candidate] of sheet.entries())
				if (await isSame(other, candidate)) twin = other;
			id = twin ?? normalizeTableStyleGuid(createOfficeGuid());
			renamed.set(guid, id);
			if (twin) continue;
		}
		const copy = sheet.root.ownerDocument!.importNode(style, true) as XmlElement;
		await takePictures(copy, source, sheet, zip, copies);
		sheet.add(id, copy);
		added.set(guid, id);
	}
	if (added.size > 0) await sheet.save(zip);
	return { added, renamed };
}
