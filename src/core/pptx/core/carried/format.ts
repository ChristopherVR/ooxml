/**
 * The text of `carriedParts`: the package parts an element brings from the file it was copied from.
 *
 * An element names its chart, diagram, object, clip or pictures by relationship ids of the slide it
 * was read from. In another file those ids name other parts, or none. A pasted element therefore
 * brings the parts along as text on the model, which undo, duplicates and shared rooms keep like any
 * other field. A save puts them into the package (`place.ts`) and takes the field off.
 *
 * The first line is the {@link CarriedHeader}; each further line is one {@link CarriedPart}. The
 * header alone tells every address outside the package, so it can be checked without reading parts.
 * The text can come from another person's client: nothing in it is trusted.
 *
 * @module core/carried/format
 */

/** The most characters of one element's text: the most a room takes as one file. */
export const MAX_CARRIED_LENGTH = 16 * 1024 * 1024;
const MAX_PARTS = 512;
const MAX_RELATIONSHIPS = 4096;
const MAX_HEADER_LENGTH = 1024 * 1024;
const MAX_VALUE_LENGTH = 8192;

/** Where the parts of a carried element are until a save gives them their place. */
const CARRIED_FOLDER = 'carried/';

/** A relationship to another carried part. */
export interface CarriedRelation {
	readonly id: string;
	readonly type: string;
	/** Name of the target among the carried parts. */
	readonly part: string;
}

/** A relationship to an address outside the package. */
export interface CarriedLink {
	/** The carried part that declares it; absent for the element itself. */
	readonly from?: string | undefined;
	readonly id: string;
	readonly type: string;
	readonly target: string;
}

export interface CarriedHeader {
	readonly v: 1;
	/** The parts the element itself names. */
	readonly relations: readonly CarriedRelation[];
	readonly links: readonly CarriedLink[];
	/** Digest of the data of an unedited chart, see `chartDigest`. */
	readonly chart?: string | undefined;
	/** The parts came from outside this page: only actions of the show itself stay in them. */
	readonly foreign?: true | undefined;
}

/** Element fields that can hold the bytes of a carried part, so that they are not kept twice. */
export const CARRIED_FIELDS = [
	'imageData',
	'originalPictureData',
	'svgData',
	'mediaData',
	'posterFrameData',
	'previewImageData',
	'oleEmbeddedData',
	'modelData',
] as const;
export type CarriedField = (typeof CARRIED_FIELDS)[number];

export interface CarriedPart {
	readonly part: string;
	/** Relationship type the part is reached by; it decides what the part may be. */
	readonly type: string;
	readonly relations?: readonly CarriedRelation[] | undefined;
	/** The bytes as base64. */
	readonly data?: string | undefined;
	/** Or the element field that has them. */
	readonly field?: CarriedField | undefined;
}

/** Name of the source an element has between its placing and its binding to a slide. */
const CARRIER = /^ppt\/slides\/carried-[0-9a-f]{16}\.xml$/u;
export const carrierName = (key: string): string => `ppt/slides/carried-${key.slice(0, 16)}.xml`;
export const isCarrier = (part: string | undefined): boolean =>
	part !== undefined && CARRIER.test(part);

export const isCarriedPath = (path: string | undefined): boolean =>
	path?.startsWith(CARRIED_FOLDER) === true;

export const carriedPath = (key: string, part: string): string => `${CARRIED_FOLDER}${key}/${part}`;

type Fields = Record<string, unknown>;

const isText = (value: unknown): value is string =>
	typeof value === 'string' && value.length > 0 && value.length <= MAX_VALUE_LENGTH;

function parseLine(line: string): Fields | undefined {
	try {
		const value: unknown = JSON.parse(line);
		return typeof value === 'object' && value !== null && !Array.isArray(value)
			? (value as Fields)
			: undefined;
	} catch {
		return undefined;
	}
}

/** The entries of a list, or `undefined` when one is not valid. */
function readList<T>(
	value: unknown,
	max: number,
	read: (item: Fields) => T | undefined,
): T[] | undefined {
	if (value === undefined) return [];
	if (!Array.isArray(value) || value.length > max) return undefined;
	const items: T[] = [];
	for (const item of value as unknown[]) {
		const entry = typeof item === 'object' && item !== null ? read(item as Fields) : undefined;
		if (entry === undefined) return undefined;
		items.push(entry);
	}
	return items;
}

const readRelation = ({ id, type, part }: Fields): CarriedRelation | undefined =>
	isText(id) && isText(type) && isText(part) ? { id, type, part } : undefined;

const readLink = ({ from, id, type, target }: Fields): CarriedLink | undefined =>
	(from === undefined || isText(from)) && isText(id) && isText(type) && isText(target)
		? { ...(from !== undefined && { from }), id, type, target }
		: undefined;

/** Whether a value from elsewhere can be the text of carried parts; {@link readCarried} reads it. */
export const mayBeCarried = (value: unknown): value is string =>
	typeof value === 'string' && value.length <= MAX_CARRIED_LENGTH && value.startsWith('{"v":1,');

function splitHeader(text: string): [header: string, rest: string] {
	const end = text.indexOf('\n');
	return end === -1 ? [text, ''] : [text.slice(0, end), text.slice(end)];
}

export function readCarriedHeader(text: unknown): CarriedHeader | undefined {
	if (!mayBeCarried(text)) return undefined;
	const [line] = splitHeader(text);
	const header = line.length <= MAX_HEADER_LENGTH ? parseLine(line) : undefined;
	const relations = header && readList(header.relations, MAX_RELATIONSHIPS, readRelation);
	const links = header && readList(header.links, MAX_RELATIONSHIPS, readLink);
	if (!relations || !links) return undefined;
	const chart = isText(header.chart) ? header.chart : undefined;
	return {
		v: 1,
		relations,
		links,
		...(chart !== undefined && { chart }),
		...(header.foreign === true && { foreign: true }),
	};
}

/** Read the whole text, or nothing of it when a part of it is not valid. */
export function readCarried(
	text: unknown,
): { header: CarriedHeader; parts: Map<string, CarriedPart> } | undefined {
	const header = readCarriedHeader(text);
	if (!header) return undefined;
	const lines = splitHeader(text as string)[1].split('\n', MAX_PARTS + 2);
	if (lines.length > MAX_PARTS + 1) return undefined;
	const parts = new Map<string, CarriedPart>();
	let relationships = header.relations.length + header.links.length;
	for (const line of lines) {
		if (line === '') continue;
		const entry = parseLine(line);
		const relations = entry && readList(entry.relations, MAX_RELATIONSHIPS, readRelation);
		if (!relations || !isText(entry.part) || !isText(entry.type) || parts.has(entry.part))
			return undefined;
		relationships += relations.length;
		const { part, type, data } = entry;
		const field = CARRIED_FIELDS.find((name) => name === entry.field);
		if (relationships > MAX_RELATIONSHIPS || (typeof data === 'string') === (field !== undefined))
			return undefined;
		parts.set(part, {
			part,
			type,
			relations,
			...(typeof data === 'string' ? { data } : { field }),
		});
	}
	return { header, parts };
}

export const writeCarried = (header: CarriedHeader, parts: Iterable<CarriedPart>): string =>
	[header, ...parts].map((line) => JSON.stringify(line)).join('\n');

const withHeader = (text: string, header: CarriedHeader): string =>
	JSON.stringify(header) + splitHeader(text)[1];

/** The text without the links that `keep` refuses; the text itself when it keeps them all. */
export function filterCarriedLinks(text: string, keep: (link: CarriedLink) => boolean): string {
	const header = readCarriedHeader(text);
	if (!header) return text;
	const links = header.links.filter(keep);
	return links.length === header.links.length ? text : withHeader(text, { ...header, links });
}

/**
 * The text of an element that came from outside this page: of its addresses only those of
 * hyperlinks stay, so nothing is read from elsewhere. `undefined` when it is no such text.
 */
export function asForeignParts(text: unknown): string | undefined {
	const header = readCarriedHeader(text);
	if (!header) return undefined;
	const links = header.links.filter(({ type }) => type.endsWith('/hyperlink'));
	return withHeader(text as string, { ...header, links, foreign: true });
}
