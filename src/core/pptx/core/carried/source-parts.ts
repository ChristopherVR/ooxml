/**
 * The parts of an open file, for the others in a shared session: which there are (`part-manifest.ts`),
 * and the text of one that somebody asks for.
 *
 * A part is known by a digest of what the archive declares of it and of the parts below it (size and
 * CRC-32), so that a whole deck is described without unpacking its pictures and clips. Names are not
 * in it: Office gives an unchanged part another name when it saves. Who gets a part from the room
 * gets that description with it, and takes nothing that differs from it ({@link checkedText}).
 *
 * @module core/carried/source-parts
 */
import { unzipSync } from 'fflate';

import { resolvePartPath, type Relationship } from '../../../opc/relationships';
import { crc32 } from '../../../opc/zip-archive';
import { declaredEntrySize } from '../../../opc/zip-limits';
import { parseDataUrlToBytes } from '../utils/data-url-utils';
import { chartDataFromBaseline } from '../core/runtime/chart-data-baseline';
import { chartDigest, digestOf } from './chart-digest';
import type { ElementCopySource } from './copy-source';
import { MAX_PARTS, readCarried, writeCarried } from './format';
import { PartGatherer } from './gather';
import type { ManifestPart } from './part-manifest';
import {
	extensionOf,
	isEmbeddedFile,
	mayLinkOut,
	partKind,
	plainType,
	relationshipKind,
} from './part-kinds';
import type { OwnSource } from './shared-parts';
import { SourceFile } from './source-file';

/** Name of a part in the text of a shared one: its place in the names of the manifest. */
export const sharedPartName = (index: number, part: string): string =>
	`p${index}.${extensionOf(part)}`;

const SLIDE_PART = /^ppt\/(?:slides|notesSlides)\/[^/]+\.xml$/u;
const byId = ({ id: a }: Relationship, { id: b }: Relationship): number =>
	a < b ? -1 : a > b ? 1 : 0;

/** Files whose macros would run in the program that opens them. */
const MACRO_FILE = /^(?:xlsm|xlsb|xltm|xlam|docm|dotm|pptm|potm|ppsm|ppam|sldm|vsdm|vstm|vssm)$/u;
const MACRO_MARKS = ['vbaProject', '/activeX/', '_\0V\0B\0A\0_\0P\0R\0O\0J\0E\0C\0T'];

/** What a package says of such parts, whatever it calls them. */
const MACRO_TYPE = /macroEnabled|vbaProject|activeX/iu;
const MAX_TYPES_BYTES = 4 * 1024 * 1024;

const decodeLatin = (bytes: Uint8Array): string => new TextDecoder('latin1').decode(bytes);

/** Whether the package in `bytes` declares a macro or control, or its declarations cannot be read. */
function declaresMacros(bytes: Uint8Array): boolean {
	let count = 0;
	try {
		const [types] = Object.values(
			unzipSync(bytes, {
				filter: ({ name, originalSize }) =>
					/^[\\/]*\[content_types\]\.xml$/iu.test(name) &&
					(count += originalSize > MAX_TYPES_BYTES ? 2 : 1) === 1,
			}),
		);
		// Without its zeros a text in UTF-16 reads the same.
		return count > 1 || (!!types && MACRO_TYPE.test(decodeLatin(types).replaceAll('\0', '')));
	} catch {
		return true;
	}
}

/**
 * Whether an embedded file has macros or ActiveX controls: these are not taken from another person.
 * The names of the parts of a package, and of the streams of an older file, are plain in its bytes.
 */
export function hasMacros(part: string, bytes: Uint8Array): boolean {
	if (MACRO_FILE.test(extensionOf(part))) return true;
	const text = decodeLatin(bytes);
	if (MACRO_MARKS.some((mark) => text.includes(mark))) return true;
	return text.startsWith('PK\x03\x04') && declaresMacros(bytes);
}

/** Of a part and those below it: its kind, extension, size and CRC-32, and what its ids lead to. */
type PartLine = readonly [
	kind: string,
	extension: string,
	sum: string,
	relations: readonly (readonly [id: string, type: string, target: string | number])[],
];

const sumOf = (bytes: Uint8Array): string => `${bytes.length} ${crc32(bytes)}`;
const digestOfLines = (lines: string): string => digestOf(lines).slice(0, 32);

/** The lines of a description, as somebody sent it. */
function readLines(description: string): readonly PartLine[] {
	try {
		const lines: unknown = JSON.parse(description);
		const isValid =
			Array.isArray(lines) &&
			lines.every(
				(line: unknown) =>
					Array.isArray(line) &&
					Array.isArray(line[3]) &&
					(line[3] as unknown[]).every((relation) => Array.isArray(relation)),
			);
		return isValid ? (lines as PartLine[]) : [];
	} catch {
		return [];
	}
}

/**
 * The text of carried parts in `text`, which somebody sent as the part with `digest`, unless
 * something in it is not of that part. Parts can be left out of it.
 */
export function checkedText(digest: string, text: string): string | undefined {
	const end = text.indexOf('\n');
	const description = text.slice(0, end);
	if (end === -1 || digestOfLines(description) !== digest) return undefined;
	const carried = text.slice(end + 1);
	const read = readCarried(carried);
	if (!read) return undefined;
	const lines = readLines(description);
	const indexes = new Map(lines.map(([, extension], at) => [`p${at}.${extension}`, at]));
	const leads = (from: string, id: string, type: string, target: string | number | undefined) =>
		lines[indexes.get(from) ?? -1]?.[3].some(
			(line) => line[0] === id && line[1] === type && line[2] === target,
		) === true;
	const isSame =
		read.header.links.every(({ from = '', id, type, target }) => leads(from, id, type, target)) &&
		[...read.parts.values()].every(({ part, type, data, relations = [] }) => {
			const line = lines[indexes.get(part) ?? -1];
			const bytes = parseDataUrlToBytes(`data:;base64,${data ?? ''}`)?.bytes;
			return (
				!!bytes &&
				line?.[0] === relationshipKind(type) &&
				line[2] === sumOf(bytes) &&
				relations.every((below) => leads(part, below.id, below.type, indexes.get(below.part)))
			);
		});
	return isSame ? carried : undefined;
}

export class SourceParts {
	readonly #file: SourceFile;
	readonly #slides = new Map<string, Promise<OwnSource | undefined>>();
	readonly #sums = new Map<string, Promise<string | undefined>>();
	readonly #lines = new Map<string, string>();
	#byDigest: Promise<Map<string, { type: string; names: readonly string[] }>> | undefined;

	constructor(private readonly source: ElementCopySource) {
		this.#file = new SourceFile(source);
	}

	/** Whether the file has `part`, or had it before the slide was deleted. */
	has(part: string): boolean {
		return this.#file.has(part) || this.source.removed.has(part);
	}

	/** What the ids of the slide or notes page `part` lead to; `undefined` when it is not here. */
	slide(part: string): Promise<OwnSource | undefined> {
		let slide = this.#slides.get(part);
		if (!slide) this.#slides.set(part, (slide = this.#describe(part)));
		return slide;
	}

	async #describe(part: string): Promise<OwnSource | undefined> {
		if (!this.has(part)) return undefined;
		const parts = new Map<string, ManifestPart>();
		const links = new Map<string, { type: string; target: string }>();
		const slides = new Set<string>();
		const relationships = await this.#file.relationships(part);
		for (const { id, type, target, mode } of relationships.values()) {
			const plain = plainType(type);
			if (mode === 'External') {
				if (mayLinkOut(plain)) links.set(id, { type: plain, target });
			} else if (relationshipKind(plain) === 'slide') slides.add(id);
			else {
				const path = resolvePartPath(part, target);
				const found = await this.#closure(path, plain);
				if (!found) continue;
				const baseline = this.source.charts.get(path);
				const chart = baseline && chartDigest(chartDataFromBaseline(baseline));
				parts.set(id, { type: plain, ...found, ...(chart !== undefined && { chart }) });
			}
		}
		return { manifest: { parts, links, slides }, relationships };
	}

	#sum(part: string): Promise<string | undefined> {
		let sum = this.#sums.get(part);
		if (!sum) this.#sums.set(part, (sum = this.#sumOf(part)));
		return sum;
	}

	async #sumOf(part: string): Promise<string | undefined> {
		const entry = this.#file.has(part) ? this.source.files[part] : undefined;
		if (!entry || entry.dir) return undefined;
		const crc = (entry as unknown as { _data?: { crc32?: unknown } })._data?.crc32;
		const size = declaredEntrySize(entry);
		if (typeof crc === 'number' && size > 0) return `${size} ${crc >>> 0}`;
		// A part this page wrote.
		const bytes = await entry.async('uint8array');
		return bytes.length > 0 ? sumOf(bytes) : undefined;
	}

	/** `part` with everything below it; `undefined` when it is of a kind that is not shared. */
	async #closure(
		part: string,
		type: string,
	): Promise<{ digest: string; names: string[] } | undefined> {
		const names: string[] = [];
		const lines: PartLine[] = [];
		const visit = async (at: string, by: string): Promise<number> => {
			const known = names.indexOf(at);
			if (known !== -1) return known;
			const sum = partKind(by, at) && names.length < MAX_PARTS ? await this.#sum(at) : undefined;
			if (sum === undefined) return -1;
			const index = names.push(at) - 1;
			const relations: [string, string, string | number][] = [];
			lines[index] = [relationshipKind(by), extensionOf(at), sum, relations];
			if (extensionOf(at) !== 'xml') return index;
			for (const below of [...(await this.#file.relationships(at)).values()].sort(byId)) {
				const plain = plainType(below.type);
				relations.push([
					below.id,
					plain,
					below.mode === 'External'
						? below.target
						: await visit(resolvePartPath(at, below.target), plain),
				]);
			}
			return index;
		};
		if ((await visit(part, type)) !== 0) return undefined;
		const description = JSON.stringify(lines);
		const digest = digestOfLines(description);
		this.#lines.set(digest, description);
		return { digest, names };
	}

	/** Every part an element of a slide can name, by its digest. */
	#index(): Promise<Map<string, { type: string; names: readonly string[] }>> {
		this.#byDigest ??= (async () => {
			const index = new Map<string, { type: string; names: readonly string[] }>();
			for (const part of Object.keys(this.source.files))
				if (SLIDE_PART.test(part))
					for (const found of (await this.slide(part))?.manifest.parts.values() ?? [])
						if (!index.has(found.digest)) index.set(found.digest, found);
			return index;
		})();
		return this.#byDigest;
	}

	/**
	 * The part with `digest` and all it needs as the text of carried parts (`format.ts`), whose names
	 * are only places in the manifest. `null` when it is here but too large for one text or, `forOthers`,
	 * has macros. `undefined` when it is not here. One `forOthers` starts with its description, for
	 * {@link checkedText}.
	 */
	async text(digest: string, forOthers: boolean): Promise<string | null | undefined> {
		const found = (await this.#index()).get(digest);
		if (!found) return undefined;
		const { type, names } = found;
		const gatherer = new PartGatherer(this.#file, new Map(), undefined, true);
		if (await gatherer.add({ id: 'r', type, part: names[0]! })) return null;
		for (const { part, type: by } of forOthers ? gatherer.parts.values() : []) {
			const bytes = isEmbeddedFile(by) && (await this.#file.bytes(part));
			if (bytes && hasMacros(part, bytes)) return null;
		}
		const name = (part: string): string => sharedPartName(names.indexOf(part), part);
		const text = writeCarried(
			{
				v: 1,
				relations: [{ id: 'r', type, part: name(names[0]!) }],
				links: gatherer.links.map((link) => ({ ...link, from: name(link.from!) })),
			},
			[...gatherer.parts.values()].map((part) => ({
				...part,
				part: name(part.part),
				...(part.relations && {
					relations: part.relations.map((below) => ({ ...below, part: name(below.part) })),
				}),
			})),
		);
		return forOthers ? `${this.#lines.get(digest)}\n${text}` : text;
	}
}
