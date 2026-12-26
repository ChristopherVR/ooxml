/** What the parts of a slide import share: the two packages, and what was copied between them. */
import type JSZip from 'jszip';
import { resolvePartPath, type Relationship } from '../../../../opc/relationships';
import { parseXml, type XmlDocument } from '../../../../xml/index';

export const PRESENTATION_PART = 'ppt/presentation.xml';

export interface DeckImport {
	/** The deck the slides are brought into. */
	readonly zip: JSZip;
	/** A private copy of the deck they come from, in the conformance class of `zip`. */
	readonly sourceZip: JSZip;
	/** The new part in `zip` by part of the source, without parts `zip` had before. */
	readonly imported: ReadonlyMap<string, string>;
	/** The relationships of the two presentation parts. */
	readonly sourceRels: ReadonlyMap<string, Relationship>;
	readonly destinationRels: ReadonlyMap<string, Relationship>;
	/** Relate the presentation part of `zip` to `part`; returns the relationship id. */
	relate(part: string, type: string): string;
}

/** The part a presentation relates to with a type for which `matches` holds. */
export function presentationPart(
	relationships: ReadonlyMap<string, Relationship>,
	matches: (type: string) => boolean,
): string | undefined {
	for (const { type, target, mode } of relationships.values())
		if (mode !== 'External' && matches(type)) return resolvePartPath(PRESENTATION_PART, target);
	return undefined;
}

/** The parts of a package by their name; a `JSZip` is one. */
export interface PartReader {
	file(name: string): Pick<JSZip.JSZipObject, 'async'> | null;
}

export async function readDocument(
	zip: PartReader,
	part: string | undefined,
): Promise<XmlDocument | undefined> {
	const xml = part && (await zip.file(part)?.async('string'));
	return xml ? parseXml(xml) : undefined;
}
