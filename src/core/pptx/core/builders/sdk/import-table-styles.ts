/**
 * The custom table styles of slides brought into another deck.
 *
 * A table names its style by GUID in `ppt/tableStyles.xml`, a part of the whole deck. The styles the
 * imported slides use are added to it. A style the deck has already is never changed: when the same
 * GUID means something else there, the imported tables get the style under a GUID of its own.
 */
import { normalizeTableStyleGuid } from '../../core/runtime/table-style-entry-parse';
import { presentationPart, type DeckImport } from './deck-import';
import { addTableStyles, isTableStyles, StyleSheet, TABLE_STYLES_PART } from './table-style-sheet';

/** A `a:tableStyleId` element, up to and after its GUID. */
const STYLE_ID =
	/(<(?:[\w.-]{1,64}:)?tableStyleId(?:\s[^<>]{0,256})?>\s{0,64})(\{?[0-9A-Fa-f-]{36}\}?)(?=\s{0,64}<\/)/gu;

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
	const { added, renamed } = await addTableStyles(
		source,
		sheet,
		zip,
		users.keys(),
		new Map(deck.imported),
		{ keepOwn },
	);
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
	if (added.size === 0) return undefined;
	if (!related) deck.relate(sheet.part, 'tableStyles');
	return sheet.part;
}
