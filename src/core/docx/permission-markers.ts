// Writes editable ranges (`w:permStart`/`w:permEnd`) the Restrict Editing pane changed. A paragraph
// whose `permissions` still equal the source keeps its markers as they were (inline-markers.ts
// carries them through edits); a changed one gets its markers rewritten from the model.
import type { Paragraph } from './model';
import type { PositionedMarker } from './range-markers';
import { getW, makeW, named, WORD_NS, type XmlDocument, type XmlElement } from './xml';

const setAttribute = (element: XmlElement, local: string, value: string) =>
	element.setAttributeNS(WORD_NS, `w:${local}`, value);

const isPermission = (element: XmlElement) =>
	named(element, 'permStart') || named(element, 'permEnd');

/**
 * The markers to drop from the source paragraph and the ones to add, or undefined when the
 * paragraph's ranges are as they were (or it is new: its ranges cannot be told from the stale
 * copy a split paragraph carries).
 */
export function changedPermissionMarkers(
	doc: XmlDocument,
	paragraph: Paragraph,
	base: Paragraph | undefined,
	source: readonly XmlElement[],
	length: number,
): { drop: Set<XmlElement>; added: PositionedMarker[] } | undefined {
	if (
		!base ||
		JSON.stringify(paragraph.permissions ?? null) === JSON.stringify(base.permissions ?? null)
	)
		return undefined;
	// A range read from a file with a marker outside this paragraph keeps its markers where they are.
	const spans = (list: Paragraph['permissions']) =>
		list?.some((range) => range.fromPrevious || range.toNext || range.startsOutside);
	if (spans(paragraph.permissions) || spans(base.permissions)) return undefined;
	// Markers of a range that opens nothing here (columns of a table, an extent that cannot be read)
	// stay, and a new range never takes the id of a marker elsewhere: it could pair with that one.
	const known = new Set((base.permissions ?? []).map(({ id }) => id));
	const drop = new Set(
		source.filter((element) => isPermission(element) && known.has(getW(element, 'id') ?? '')),
	);
	const taken = new Set(
		['permStart', 'permEnd']
			.flatMap((name) => Array.from(doc.getElementsByTagNameNS(WORD_NS, name)))
			.filter((element) => !drop.has(element))
			.map((element) => getW(element, 'id') ?? ''),
	);
	let serial = Math.max(0, ...[...taken].map((id) => Number(id) || 0));
	const freeId = (id: string) => (known.has(id) || !taken.has(id) ? id : String(++serial));
	const added: PositionedMarker[] = [];
	for (const range of paragraph.permissions ?? []) {
		const id = freeId(range.id);
		const start = makeW(doc, 'permStart');
		setAttribute(start, 'id', id);
		if (range.group !== undefined) setAttribute(start, 'edGrp', range.group);
		if (range.user !== undefined) setAttribute(start, 'ed', range.user);
		const end = makeW(doc, 'permEnd');
		setAttribute(end, 'id', id);
		added.push(
			{ element: start, position: Math.min(range.from, length), source: range.from, opening: true },
			{ element: end, position: Math.min(range.to, length), source: range.to, opening: false },
		);
	}
	return { drop, added };
}
