/**
 * The embedded fonts of slides brought into another deck.
 *
 * Only faces the imported slides name are taken, and only those whose licence (OS/2 `fsType`) allows
 * a copy in another editable file. A face the deck embeds already stays as it is: its data can cover
 * other characters, so that is reported when the two are not the same.
 */
import type JSZip from 'jszip';
import { equalByteSlices } from '../../../../opc/byte-equality';
import { ensureContentTypeOverride } from '../../../../opc/package';
import { getRelationshipId, resolvePartPath } from '../../../../opc/relationships';
import {
	embeddingPermission,
	mayEmbedFontInEditableDocument,
} from '../../../../text/truetype/embedding';
import { elements, type XmlElement } from '../../../../xml/index';
import { decodeXmlEntities } from '../../../../xml/lite-doc';
import { resolveEmbeddedFontGuid } from '../../utils/deferred-embedded-font';
import { readEmbeddedFontPartFsType } from '../../utils/embedded-font-permission';
import { PRESENTATION_PART, type DeckImport } from './deck-import';

/** All the font data of one import: what Insert > Reuse Slides takes as a whole presentation. */
export const MAX_IMPORTED_FONT_BYTES = 64 * 1024 * 1024;
const FONT_TYPE = 'application/x-fontdata';
const TYPEFACE = /\btypeface\s{0,8}=\s{0,8}(?:"([^"<]{1,256})"|'([^'<]{1,256})')/gu;

/** Why an embedded font of the source is not in the deck. */
export type FontLeftOutReason =
	/** Its licence does not allow embedding it in another editable file. */
	| 'fontLicence'
	/** The fonts of the slides are larger than {@link MAX_IMPORTED_FONT_BYTES} together. */
	| 'fontSize'
	/** The deck embeds a face of the same name with other data. */
	| 'fontKept'
	/** The source names a font part it does not have. */
	| 'fontMissing';

export interface FontLeftOut {
	readonly reason: FontLeftOutReason;
	readonly font: string;
}

/** `CT_Presentation` children after `embeddedFontLst`. */
const AFTER_FONTS: ReadonlySet<string> = new Set([
	'custShowLst',
	'photoAlbum',
	'custDataLst',
	'kinsoku',
	'defaultTextStyle',
	'modifyVerifier',
	'extLst',
]);
const FACES = ['regular', 'bold', 'italic', 'boldItalic'];

const child = (parent: XmlElement | undefined, name: string) =>
	parent && elements(parent).find(({ localName }) => localName === name);
const typefaceOf = (entry: XmlElement) => child(entry, 'font')?.getAttribute('typeface')?.trim();
const keyOf = (typeface: string) => typeface.trim().toLowerCase();

/** A free name for a copy of `part`, which keeps its file name: that can hold the key of the data. */
function freeName(zip: JSZip, part: string): string {
	const start = part.lastIndexOf('/') + 1;
	let name = part;
	for (let index = 1; zip.file(name); index++)
		name = `${part.slice(0, start)}font${index}-${part.slice(start)}`;
	return name;
}

/** The names of the typefaces the given parts of `zip` use. */
async function usedTypefaces({ zip }: DeckImport, parts: Iterable<string>): Promise<Set<string>> {
	const used = new Set<string>();
	for (const part of parts) {
		if (!part.endsWith('.xml')) continue;
		const xml = (await zip.file(part)?.async('string')) ?? '';
		for (const [, double, single] of xml.matchAll(TYPEFACE)) {
			const name = double ?? single ?? '';
			used.add(keyOf(decodeXmlEntities(name) ?? name));
		}
	}
	return used;
}

/**
 * Add the embedded fonts that `parts` of the deck name to `root`, its presentation element. Returns
 * how many faces were added, and what stayed behind.
 */
export async function importEmbeddedFonts(
	deck: DeckImport,
	root: XmlElement,
	sourceRoot: XmlElement,
	parts: Iterable<string>,
	maxBytes = MAX_IMPORTED_FONT_BYTES,
): Promise<{ added: number; leftOut: FontLeftOut[] }> {
	const { zip, sourceZip } = deck;
	const document = root.ownerDocument!;
	const ns = root.namespaceURI ?? '';
	const leftOut: FontLeftOut[] = [];
	const used = await usedTypefaces(deck, parts);
	const ownList = child(root, 'embeddedFontLst');
	const list = ownList ?? document.createElementNS(ns, 'p:embeddedFontLst');
	const copies = new Map<string, string>();
	let left = maxBytes;
	let added = 0;

	const report = (reason: FontLeftOutReason, font: string) => {
		if (!leftOut.some((entry) => entry.reason === reason && entry.font === font))
			leftOut.push({ reason, font });
	};
	const bytesOf = async (from: 'source' | 'own', face: XmlElement) => {
		const relationships = from === 'own' ? deck.destinationRels : deck.sourceRels;
		const relationship = relationships.get(getRelationshipId(face) ?? '');
		if (!relationship || relationship.mode === 'External') return undefined;
		const part = resolvePartPath(PRESENTATION_PART, relationship.target);
		const bytes = await (from === 'own' ? zip : sourceZip).file(part)?.async('uint8array');
		return bytes?.length ? { part, bytes } : undefined;
	};

	for (const entry of elements(child(sourceRoot, 'embeddedFontLst') ?? sourceRoot)) {
		const typeface = entry.localName === 'embeddedFont' && typefaceOf(entry);
		if (!typeface || !used.has(keyOf(typeface))) continue;
		// A file can list the faces of one typeface apart.
		const owned = elements(list).filter(
			(other) => keyOf(typefaceOf(other) ?? '') === keyOf(typeface),
		);
		for (const name of FACES) {
			const face = child(entry, name);
			if (!face) continue;
			const found = await bytesOf('source', face);
			if (!found) {
				report('fontMissing', typeface);
				continue;
			}
			const { part, bytes } = found;
			const ownFace = owned.map((other) => child(other, name)).find((other) => other);
			if (ownFace) {
				const kept = await bytesOf('own', ownFace);
				if (!kept || !equalByteSlices(kept.bytes, bytes)) report('fontKept', typeface);
				continue;
			}
			const fontKey = face.getAttribute('fontKey') ?? undefined;
			const guid = resolveEmbeddedFontGuid({
				name: typeface,
				bold: false,
				italic: false,
				originalRId: '',
				partPath: part,
				originalPartBytes: bytes,
				fontKey,
			});
			const fsType = readEmbeddedFontPartFsType(bytes, guid);
			if (fsType !== undefined && !mayEmbedFontInEditableDocument(embeddingPermission(fsType))) {
				report('fontLicence', typeface);
				continue;
			}
			let copy = copies.get(part);
			if (!copy) {
				if (bytes.length > left) {
					report('fontSize', typeface);
					continue;
				}
				left -= bytes.length;
				copy = freeName(zip, part);
				copies.set(part, copy);
				zip.file(copy, bytes);
				await ensureContentTypeOverride(zip, copy, FONT_TYPE);
			}
			let own = owned[0];
			if (!own) {
				own = document.createElementNS(ns, 'p:embeddedFont');
				own.appendChild(document.importNode(child(entry, 'font')!, true));
				list.appendChild(own);
				owned.push(own);
			}
			const copied = document.importNode(face, true) as XmlElement;
			for (const attribute of Array.from(copied.attributes))
				if (attribute.localName === 'id') attribute.value = deck.relate(copy, 'font');
			const later = FACES.slice(FACES.indexOf(name) + 1);
			own.insertBefore(
				copied,
				elements(own).find(({ localName }) => later.includes(localName)) ?? null,
			);
			added += 1;
		}
	}
	if (added > 0 && !ownList) {
		root.insertBefore(
			list,
			elements(root).find(({ localName }) => AFTER_FONTS.has(localName)) ?? null,
		);
		// PowerPoint only keeps embedded fonts in a file that says it has them.
		if (!root.hasAttribute('embedTrueTypeFonts')) root.setAttribute('embedTrueTypeFonts', '1');
	}
	return { added, leftOut };
}
