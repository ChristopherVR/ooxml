// Writes editable ranges (`w:permStart`/`w:permEnd`) the Restrict Editing pane changed. A paragraph
// whose `permissions` still equal the source keeps its markers as they were (inline-markers.ts
// carries them through edits); a changed one gets its markers rewritten from the model.
import type { PermissionRange } from './form-field-model';
import type { Paragraph } from './model';
import type { PositionedMarker } from './range-markers';
import { getW, makeW, named, WORD_NS, type XmlDocument, type XmlElement } from './xml';

const isPermission = (element: XmlElement) =>
	named(element, 'permStart') || named(element, 'permEnd');

/**
 * The `w:id` that pairs a range's markers, a whole number (`01` is `1`), or undefined for a marker
 * whose id is none or does not fit in the 32 bits it has.
 */
export function permissionId(marker: XmlElement): string | undefined {
	const written = getW(marker, 'id')?.trim();
	if (!written || !/^[+-]?\d+$/.test(written)) return undefined;
	const id = Number(written);
	return id === (id | 0) ? String(id) : undefined;
}

export function permissionMarker(
	doc: XmlDocument,
	name: 'permStart' | 'permEnd',
	{ id, group, user }: Pick<PermissionRange, 'id' | 'group' | 'user'>,
): XmlElement {
	const marker = makeW(doc, name);
	const set = (local: string, value: string | undefined) => {
		if (value !== undefined) marker.setAttributeNS(WORD_NS, `w:${local}`, value);
	};
	set('id', id);
	if (name === 'permStart') {
		set('edGrp', group);
		set('ed', user);
	}
	return marker;
}

/** Ranges written for a paragraph alone, `instead` of the ranges with those ids in the model. */
interface OwnRanges {
	instead: ReadonlySet<string>;
	ranges: readonly PermissionRange[];
}

const ownRanges = new WeakMap<Paragraph, OwnRanges>();

/** Has `paragraph`, a new one too, written with `own` (split-moved-ranges.ts). */
export const writeOwnRanges = (paragraph: Paragraph, own: OwnRanges): void => {
	ownRanges.set(paragraph, own);
};

/**
 * The markers to drop from the source paragraph and the ones to add, or undefined when the
 * paragraph's ranges are as they were (or it is new: its ranges cannot be told from the stale
 * copy a split paragraph carries, unless `writeOwnRanges` gave it some).
 */
export function changedPermissionMarkers(
	doc: XmlDocument,
	paragraph: Paragraph,
	base: Paragraph | undefined,
	source: readonly XmlElement[],
	length: number,
): { drop: Set<XmlElement>; added: PositionedMarker[] } | undefined {
	const own = ownRanges.get(paragraph);
	// A range read from a file with a marker outside this paragraph keeps its markers where they are.
	const outside = new Set(
		[...(paragraph.permissions ?? []), ...(base?.permissions ?? [])]
			.filter((range) => range.fromPrevious || range.toNext || range.startsOutside)
			.map(({ id }) => id),
	);
	const rest = (list: Paragraph['permissions'] = []) =>
		list.filter(({ id }) => !outside.has(id) && !own?.instead.has(id));
	const [now, was] = [rest(paragraph.permissions), rest(base?.permissions)];
	const rewritten = base && JSON.stringify(now) !== JSON.stringify(was);
	if (!own && !rewritten) return undefined;
	// Markers of a range that opens nothing here (columns of a table, an extent that cannot be read)
	// stay.
	const known = new Set(rewritten ? was.map(({ id }) => id) : []);
	const drop = new Set(
		source.filter((element) => isPermission(element) && known.has(permissionId(element) ?? '')),
	);
	const added = [...(own?.ranges ?? []), ...(rewritten ? now : [])].flatMap(
		(range): PositionedMarker[] => [
			{
				element: permissionMarker(doc, 'permStart', range),
				position: Math.min(range.from, length),
				source: range.from,
				opening: true,
			},
			{
				element: permissionMarker(doc, 'permEnd', range),
				position: Math.min(range.to, length),
				source: range.to,
				opening: false,
			},
		],
	);
	return { drop, added };
}
