/**
 * Put the parts of elements that came from another file into the package, before a save binds
 * elements to their slides.
 *
 * An element's parts are read from its own text (`format.ts`), which another person's client may
 * have written: a part is only written when it is of a known kind, its XML reads without a document
 * type declaration and has the root element of that kind, and its name comes from here. A reference
 * without such a part is taken off the element, so the save always has everything the slide names.
 *
 * Each placed element then has a source of its own (`carriers`), whose relationships lead to the
 * parts, and is bound to its slide like a copy made on another slide of this deck.
 *
 * @module core/carried/place
 */
import type JSZip from 'jszip';
import { equalByteSlices } from '../../../opc/byte-equality';
import { allocatePartName, relativePartTarget } from '../../../opc/clone-part-graph';
import { ensureContentTypeOverride } from '../../../opc/package';
import {
	buildRelationshipsXml,
	relationshipsPartFor,
	type Relationship,
} from '../../../opc/relationships';
import { buildXml } from '../../../xml/index';
import { isShowAction } from '../core/runtime/acting-content';
import { elementRelationshipIds } from '../core/runtime/element-relationship-ids';
import type { PptxChartData, PptxElement } from '../types';
import { deepCloneData } from '../utils/clone-utils';
import { fetchUrlToBytes, parseDataUrlToBytes } from '../utils/data-url-utils';
import { newPicturePart, noteClipPart } from '../utils/new-picture-parts';
import { chartDigest, digestOf } from './chart-digest';
import { deckRecord, needsPlacing, type PlacedParts } from './copy-source';
import { detach, type LeftOutReason } from './detach';
import {
	carrierName,
	isCarriedPath,
	readCarried,
	type CarriedHeader,
	type CarriedPart,
} from './format';
import { readXmlPart, removeNodes } from './gather';
import { extensionOf, isEmbeddedFile, mayLinkOut, partKind, type PartKind } from './part-kinds';
import { relativeTarget, renameParts } from './part-names';

export interface PlaceCarriedInput {
	readonly zip: JSZip;
	/** Other people take part, so links with an action that is not one of the show are not kept. */
	readonly shared: boolean;
	/** The part of this chart, named in `data`, has exactly what `data` says. */
	readonly onChart: (data: PptxChartData) => void;
	/** Something the element brought could not be placed. */
	readonly onLeftOut: (element: PptxElement, reasons: ReadonlySet<LeftOutReason>) => void;
}

const NONE: ReadonlySet<LeftOutReason> = new Set();

const IMAGE = partKind('image', 'image.png');

const fieldOf = (element: PptxElement, { field }: CarriedPart): unknown =>
	field && (element as unknown as Record<string, unknown>)[field];

const isXml = (part: string): boolean => extensionOf(part) === 'xml';
const originalName = (part: string): string => part.replace(/^carried\/[^/]*\//u, '');

/** The parts of one element, or of a layout (`place-layout.ts`). */
export class Placer {
	/** Name in the package by name among the carried parts. */
	readonly names = new Map<string, string>();
	readonly #failed = new Set<string>();

	constructor(
		private readonly input: Pick<PlaceCarriedInput, 'zip' | 'shared'>,
		private readonly element: PptxElement,
		private readonly header: CarriedHeader,
		private readonly parts: ReadonlyMap<string, CarriedPart>,
		/** The names an earlier save gave the parts of the same text. */
		private readonly known: ReadonlyMap<string, string>,
		private readonly kindOf: typeof partKind = partKind,
	) {}

	async put(part: string, type: string): Promise<string | undefined> {
		const entry = this.parts.get(part);
		const kind = entry && this.kindOf(entry.type, part);
		if (!kind || this.kindOf(type, part)?.stem !== kind.stem || this.#failed.has(part))
			return undefined;
		const placed = this.names.get(part) ?? this.known.get(part);
		if (placed !== undefined) return placed;
		const name = await (isXml(part) ? this.#putXml(entry) : this.#putBytes(entry, kind));
		if (name === undefined) this.#failed.add(part);
		return name;
	}

	async #bytes(entry: CarriedPart): Promise<{ bytes: Uint8Array; extension: string } | undefined> {
		const own = extensionOf(entry.part);
		if (!entry.field) {
			const data = parseDataUrlToBytes(`data:application/octet-stream;base64,${entry.data ?? ''}`);
			return data?.bytes.length ? { bytes: data.bytes, extension: own } : undefined;
		}
		const url = fieldOf(this.element, entry);
		if (typeof url !== 'string') return undefined;
		const found =
			parseDataUrlToBytes(url) ??
			(await fetchUrlToBytes(url, { allowedSchemes: new Set(['blob:']) }));
		if (!found?.bytes.length) return undefined;
		// The picture can have been edited since: then it can be of another format as well.
		const kind = this.kindOf(entry.type, entry.part);
		const type = kind?.stem === IMAGE?.stem ? kind?.types[found.extension] : undefined;
		const same = type === undefined || type === kind?.types[own];
		return { bytes: found.bytes, extension: same ? own : found.extension };
	}

	async #putBytes(entry: CarriedPart, kind: PartKind): Promise<string | undefined> {
		const { zip } = this.input;
		const found = await this.#bytes(entry);
		const type = found && kind.types[found.extension];
		if (!found || !type) return undefined;
		const { bytes, extension } = found;
		const first = `${kind.stem}1.${extension}`;
		let name = kind.shared && (await this.#partHere(entry.part, extension, bytes));
		if (!name) {
			if (kind.shared) name = newPicturePart(zip, bytes, extension, () => this.#allocate(first));
			else zip.file((name = this.#allocate(first)), bytes);
			await ensureContentTypeOverride(zip, name, type);
			// The room carries the file: an earlier version that nothing shows any more can go.
			if (this.input.shared && isEmbeddedFile(entry.type)) noteClipPart(zip, name);
		}
		this.names.set(entry.part, name);
		return name;
	}

	/** The part of the same name and bytes: the file of the element was opened again. */
	async #partHere(part: string, extension: string, bytes: Uint8Array): Promise<string | undefined> {
		const name = originalName(part);
		if (!name.startsWith('ppt/media/') || extensionOf(name) !== extension) return undefined;
		const there = await this.input.zip.file(name)?.async('uint8array');
		return there && equalByteSlices(there, bytes) ? name : undefined;
	}

	#allocate(first: string): string {
		return allocatePartName(new Set(Object.keys(this.input.zip.files)), first);
	}

	async #putXml(entry: CarriedPart): Promise<string | undefined> {
		const { zip, shared } = this.input;
		const { part } = entry;
		const found = await this.#bytes(entry);
		const read = found && readXmlPart(found.bytes);
		const root = read?.document.documentElement.localName ?? '';
		const kind = read && this.kindOf(entry.type, part, root);
		if (!kind) return undefined;
		const name = this.#allocate(`${kind.stem}1.xml`);
		// Keeps the name for the parts below, and ends a circle of them.
		zip.file(name, found.bytes);
		this.names.set(part, name);
		const relationships = new Map<string, Relationship>();
		for (const { id, type, part: below } of entry.relations ?? []) {
			const target = await this.put(below, type);
			if (target === undefined) continue;
			relationships.set(id, {
				id,
				type,
				mode: 'Internal',
				target: relativePartTarget(name, target),
			});
		}
		for (const { from, id, type, target } of this.header.links)
			if (from === part && mayLinkOut(type))
				relationships.set(id, { id, type, mode: 'External', target });
		const removed = removeNodes(
			read.document,
			(id) => !relationships.has(id),
			(action) => shared && !isShowAction(action),
		);
		if (!removed) {
			zip.remove(name);
			this.names.delete(part);
			return undefined;
		}
		if (removed.count > 0 || read.normalized) zip.file(name, buildXml(read.document));
		if (relationships.size > 0)
			zip.file(relationshipsPartFor(name), buildRelationshipsXml(relationships));
		await ensureContentTypeOverride(zip, name, kind.types.xml!);
		return name;
	}
}

/** The names of an earlier save, if every part is still there and the fields hold what they did. */
function knownNames(
	placed: PlacedParts | undefined,
	fields: ReadonlyMap<string, unknown>,
	zip: JSZip,
): ReadonlyMap<string, string> {
	const stands =
		placed &&
		[...placed.names.values()].every((name) => zip.file(name)) &&
		[...fields].every(([part, value]) => placed.fields.get(part) === value);
	return stands ? placed.names : new Map<string, string>();
}

async function placeOne(element: PptxElement, input: PlaceCarriedInput): Promise<boolean> {
	const { zip } = input;
	const record = deckRecord(zip);
	const text = element.carriedParts;
	const source = element.relationshipSourcePath;
	const read = readCarried(text);
	const table = new Map<string, Relationship>();
	let names: ReadonlyMap<string, string> = new Map();
	if (read && text !== undefined) {
		const { header, parts } = read;
		// Another copy of the same text gets parts of its own: these can have been edited since. Which
		// links and actions stay depends on who takes part.
		const memo = digestOf(`${input.shared}\n${element.id}\n${text}`);
		const fields = new Map(
			[...parts.values()]
				.filter(({ field }) => field !== undefined)
				.map((part) => [part.part, fieldOf(element, part)] as const),
		);
		const known = knownNames(record.placed.get(memo), fields, zip);
		const placer = new Placer(input, element, header, parts, known);
		const targets: [Omit<Relationship, 'target'>, string][] = [];
		for (const { id, type, part } of header.relations) {
			const target = await placer.put(part, type);
			if (target !== undefined) targets.push([{ id, type, mode: 'Internal' }, target]);
		}
		names = new Map([...known, ...placer.names]);
		record.placed.set(memo, { names, fields });
		const key = digestOf(JSON.stringify([targets, header.links]));
		for (const [relationship, target] of targets)
			table.set(relationship.id, {
				...relationship,
				target: relativePartTarget(carrierName(key), target),
			});
		for (const { from, id, type, target } of header.links)
			if (from === undefined && mayLinkOut(type))
				table.set(id, { id, type, mode: 'External', target });
		record.carriers.set(carrierName(key), table);
		return finish(carrierName(key), header.chart);
	}
	return finish(undefined, undefined);

	// Runs without a pause: the element can be edited while its parts are read and written.
	function finish(carrier: string | undefined, chart: string | undefined): boolean {
		const copy = deepCloneData(element);
		const lost = new Map<string, LeftOutReason>();
		for (const id of elementRelationshipIds(copy)) if (!table.has(id)) lost.set(id, 'part');
		const unedited =
			chart !== undefined &&
			copy.type === 'chart' &&
			!!copy.chartData &&
			chartDigest(copy.chartData) === chart;
		const { element: placed, reasons } =
			lost.size > 0 ? detach(copy, lost, false) : { element: copy, reasons: NONE };
		if (reasons.size > 0) input.onLeftOut(element, reasons);
		if (!placed) return false;
		renameParts(
			placed,
			source ?? '',
			names,
			relativeTarget(carrier ?? 'ppt/slides/slide.xml'),
			isCarriedPath,
		);
		delete placed.carriedParts;
		if (carrier && elementRelationshipIds(placed).size > 0) placed.relationshipSourcePath = carrier;
		else delete placed.relationshipSourcePath;
		// In place, so that every list and view that holds the element has the placed one.
		for (const key of Object.keys(element))
			if (!(key in placed)) delete (element as unknown as Record<string, unknown>)[key];
		Object.assign(element, placed);
		if (unedited && element.type === 'chart' && element.chartData?.chartPartPath)
			input.onChart(element.chartData);
		return true;
	}
}

/**
 * Place what the elements in `elements` carry, groups included. Returns the list itself, or a new
 * one without the elements of which nothing is left.
 */
export async function placeCarriedParts(
	elements: PptxElement[],
	input: PlaceCarriedInput,
): Promise<PptxElement[]> {
	const gone = new Set<PptxElement>();
	for (const element of elements) {
		if (needsPlacing(element, input.zip) && !(await placeOne(element, input))) gone.add(element);
		else if (element.type === 'group') {
			const children = await placeCarriedParts(element.children, input);
			if (children !== element.children) element.children = children;
		}
	}
	return gone.size > 0 ? elements.filter((element) => !gone.has(element)) : elements;
}
