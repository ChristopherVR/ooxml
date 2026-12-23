/**
 * Turn elements copied from another file into elements of this one.
 *
 * Every id and part path of a copied element belongs to its file. Here the parts they name are read
 * from the snapshot the copy kept (`copy-source.ts`) and put on the element as text
 * (`format.ts`), its pictures and clips become inline data, and what only the other file has (a
 * slide to jump to) is taken off and reported. The result says nothing about either package, so it
 * can be undone, duplicated, copied on and shared until a save places the parts (`place.ts`).
 *
 * @module core/carried/adopt
 */
import type JSZip from 'jszip';
import { equalByteSlices } from '../../../opc/byte-equality';
import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from '../../../opc/relationships';
import { matchesChartDataBaseline } from '../core/runtime/chart-data-baseline';
import { elementRelationshipIds } from '../core/runtime/element-relationship-ids';
import { olePartPath } from '../core/runtime/save-shape-xml-ole';
import type { PptxElement } from '../types';
import { deepCloneData } from '../utils/clone-utils';
import { chartDigest, hex } from './chart-digest';
import type { ElementCopySource } from './copy-source';
import { detach, detachConnectors, type LeftOutReason } from './detach';
import { sharedOrder, jumpsFit, type DeckOrder } from './deck-order';
import { heldParts, inlineShown, inlineUrl } from './display';
import {
	carriedPath,
	readCarriedHeader,
	writeCarried,
	type CarriedHeader,
	type CarriedLink,
	type CarriedRelation,
} from './format';
import { PartGatherer, type PartReader } from './gather';
import { mayLinkOut, plainType, relationshipKind } from './part-kinds';
import { renameParts, rootedTarget } from './part-names';

export interface AdoptedElements {
	/** The elements in their order; one of which nothing could be shown is not in it. */
	readonly elements: PptxElement[];
	/** What was left out, each reason once. */
	readonly leftOut: readonly LeftOutReason[];
}

/** The open file the elements are pasted into. */
export interface AdoptingDeck {
	readonly zip: JSZip;
	/** URL of a picture part, as the loader gives it. */
	pictureUrl(part: string): Promise<string | undefined>;
}

/** The largest clip that goes over the clipboard of the system. */
const MAX_TRANSFERRED_BYTES = 16 * 1024 * 1024;

/** Reads the snapshot of the file the elements come from; each part is unpacked once. */
class SourceFile implements PartReader {
	readonly #bytes = new Map<string, Promise<Uint8Array | undefined>>();

	constructor(private readonly source: ElementCopySource) {}

	bytes(part: string): Promise<Uint8Array | undefined> {
		let bytes = this.#bytes.get(part);
		if (!bytes) this.#bytes.set(part, (bytes = this.#read(part)));
		return bytes;
	}

	async #read(part: string): Promise<Uint8Array | undefined> {
		const entry = Object.hasOwn(this.source.files, part) ? this.source.files[part] : undefined;
		return entry && !entry.dir ? entry.async('uint8array') : undefined;
	}

	has(part: string): boolean {
		return Object.hasOwn(this.source.files, part);
	}

	async relationships(part: string): Promise<ReadonlyMap<string, Relationship>> {
		const carrier = this.source.carriers.get(part);
		if (carrier) return carrier;
		const name = relationshipsPartFor(part);
		const entry = this.has(part) ? this.source.files[name] : this.source.removed.get(part);
		return parseRelationships(await entry?.async('string'));
	}
}

/** Compares the file of a copy with the one it is pasted into: is it the same file, opened again? */
class Home {
	#order: Promise<DeckOrder | undefined> | undefined;

	constructor(
		private readonly file: SourceFile,
		private readonly zip: JSZip,
	) {}

	/**
	 * Whether `element` finds everything it names here too, byte for byte and under the same ids.
	 * Then it stays as it is and shares its parts as before. An element that leads to a slide also
	 * needs the slides in the same order, since the model names them by position.
	 */
	async has(element: PptxElement, source: string): Promise<boolean> {
		if (element.carriedParts || !this.zip.file(source)) return false;
		const ids = elementRelationshipIds(element);
		const jumps =
			element.type === 'zoom' || detach(deepCloneData(element), new Map(), true).reasons.size > 0;
		if (jumps) {
			this.#order ??= sharedOrder((part) => this.file.bytes(part), this.#bytes);
			const order = await this.#order;
			if (!order || !jumpsFit(element, source, order)) return false;
		} else if (ids.size === 0) return false;
		return this.#same(source, ids, new Set());
	}

	readonly #bytes = async (part: string): Promise<Uint8Array | undefined> =>
		this.zip.file(part)?.async('uint8array');

	async #same(
		part: string,
		ids: ReadonlySet<string> | undefined,
		seen: Set<string>,
	): Promise<boolean> {
		if (seen.has(part)) return true;
		seen.add(part);
		const mine = await this.file.relationships(part);
		const rels = await this.zip.file(relationshipsPartFor(part))?.async('string');
		const theirs = parseRelationships(rels);
		for (const id of ids ?? mine.keys()) {
			const [a, b] = [mine.get(id), theirs.get(id)];
			if (!a || !b || a.type !== b.type || a.mode !== b.mode || a.target !== b.target) return false;
			if (a.mode === 'External') continue;
			const target = resolvePartPath(part, a.target);
			if (relationshipKind(a.type) === 'slide') {
				if (!this.zip.file(target)) return false;
				continue;
			}
			const [left, right] = await Promise.all([this.file.bytes(target), this.#bytes(target)]);
			if (!left || !right || !equalByteSlices(left, right)) return false;
			if (!(await this.#same(target, undefined, seen))) return false;
		}
		return true;
	}
}

/** Show the pictures of an element that stays as it is by the URLs of `deck`. */
async function refreshUrls(
	value: unknown,
	source: ElementCopySource,
	deck: AdoptingDeck,
): Promise<void> {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return;
	for (const [key, child] of Object.entries(value as Record<string, unknown>)) {
		if (typeof child !== 'string') {
			if (!/^raw|^children$/u.test(key)) await refreshUrls(child, source, deck);
			continue;
		}
		if (!child.startsWith('blob:')) continue;
		const part = source.shown.get(child);
		const url = part === undefined ? await inlineUrl(child) : await deck.pictureUrl(part);
		if (url) (value as Record<string, unknown>)[key] = url;
		else delete (value as Record<string, unknown>)[key];
	}
}

const ownWorkbook = (element: PptxElement): string | undefined => {
	const data = element.type === 'chart' ? element.chartData : undefined;
	const external = data?.externalData;
	return data?.chartPartPath && external?.targetPath && !external.isExternal
		? resolvePartPath(data.chartPartPath, external.targetPath)
		: undefined;
};

/** One element without the children of a group; `element` is a private copy. */
async function adoptOne(
	element: PptxElement,
	source: ElementCopySource,
	file: SourceFile,
	report: Set<LeftOutReason>,
	maxBytes?: number,
): Promise<PptxElement | undefined> {
	const from = element.relationshipSourcePath ?? '';
	const chart = element.type === 'chart' ? element.chartData : undefined;
	// Before its pictures change: an edited chart is written again from its data.
	const unedited =
		chart?.chartPartPath !== undefined &&
		matchesChartDataBaseline(source.charts.get(chart.chartPartPath), chart);
	const before = readCarriedHeader(element.carriedParts);
	if (!before) delete element.carriedParts;
	await inlineShown(element, {
		bytes: (part) => file.bytes(part),
		partOf: (url) => source.shown.get(url),
		maxBytes,
	});
	const olePart =
		element.type === 'ole' && element.oleTarget && !element.isLinked
			? olePartPath(from, element.oleTarget)
			: undefined;
	const gatherer = new PartGatherer(
		file,
		before ? new Map() : await heldParts(element, (part) => file.bytes(part), olePart),
	);
	const lost = new Map<string, LeftOutReason>();
	const relations: CarriedRelation[] = [];
	const links: CarriedLink[] = [];
	const kept = new Set(
		before &&
			[...before.relations, ...before.links.filter((link) => !link.from)].map(({ id }) => id),
	);
	const table = before ? new Map<string, Relationship>() : await file.relationships(from);
	for (const id of elementRelationshipIds(element)) {
		if (kept.has(id)) continue;
		const relationship = table.get(id);
		if (!relationship) {
			lost.set(id, 'part');
			continue;
		}
		const { type, target, mode } = relationship;
		const part = resolvePartPath(from, target);
		if (mode === 'External') {
			if (mayLinkOut(type)) links.push({ id, type: plainType(type), target });
			else lost.set(id, 'part');
		} else if (relationshipKind(type) === 'slide') lost.set(id, 'slideLink');
		else if (await gatherer.add(part, type)) relations.push({ id, type: plainType(type), part });
		else lost.set(id, 'part');
	}
	if (gatherer.droppedJump) report.add('slideLink');
	if (gatherer.droppedPart) report.add('part');
	const detached = detach(element, lost, true);
	for (const reason of detached.reasons) report.add(reason);
	const adopted = detached.element;
	if (!adopted) return undefined;
	delete adopted.relationshipSourcePath;
	// Only read when a file is opened, as a target on the slide it was on.
	if (adopted.type === 'ole' && !adopted.previewImage?.startsWith('data:'))
		delete adopted.previewImage;
	const { parts } = gatherer;
	const workbook = ownWorkbook(adopted);
	if (adopted.type === 'chart' && adopted.chartData) {
		const data = { ...adopted.chartData };
		delete data.savedRevision;
		if (workbook !== undefined && !before && !parts.has(workbook)) delete data.externalData;
		adopted.chartData = data;
	}
	// An element that was made again names no ids: it goes without the parts it had.
	const ids = elementRelationshipIds(adopted);
	const used = relations.filter(({ id }) => ids.has(id));
	const usedLinks = links.filter(({ id }) => ids.has(id));
	if (before) {
		if (ids.size > 0) adopted.relationshipSourcePath = from;
		else delete adopted.carriedParts;
		return adopted;
	}
	const needed = used.length > 0;
	const key = hex(globalThis.crypto.getRandomValues(new Uint8Array(8)));
	const names = new Map(
		needed ? [...parts.keys()].map((part) => [part, carriedPath(key, part)] as const) : [],
	);
	renameParts(adopted, from, names, rootedTarget, (part) => file.has(part));
	if (!needed && usedLinks.length === 0) return adopted;
	const named = (list: readonly CarriedRelation[]): CarriedRelation[] =>
		list.map((relation) => ({ ...relation, part: names.get(relation.part)! }));
	const header: CarriedHeader = {
		v: 1,
		relations: named(used),
		links: [
			...usedLinks,
			...(needed ? gatherer.links : []).map((link) => ({ ...link, from: names.get(link.from!)! })),
		],
		...(unedited && adopted.type === 'chart' && adopted.chartData
			? { chart: chartDigest(adopted.chartData) }
			: {}),
	};
	adopted.carriedParts = writeCarried(
		header,
		(needed ? [...parts.values()] : []).map((part) => ({
			...part,
			part: names.get(part.part)!,
			...(part.relations && { relations: named(part.relations) }),
		})),
	);
	adopted.relationshipSourcePath = carriedPath(key, 'source.xml');
	return adopted;
}

/** Each kind of place a picture's fingerprint can be on; it names the other package. */
function forgetPackage(value: unknown): void {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return;
	delete (value as { packageFingerprint?: unknown }).packageFingerprint;
	for (const [key, child] of Object.entries(value))
		if (!/^raw|xml$/iu.test(key)) forgetPackage(child);
}

/**
 * `elements`, copied from `source`, as elements of `deck`, or of any deck without one. The elements
 * given are not changed. Within one deck a copy shares the parts it names and needs none of this.
 */
export async function adoptElements(
	elements: readonly PptxElement[],
	source: ElementCopySource,
	deck?: AdoptingDeck,
): Promise<AdoptedElements> {
	const file = new SourceFile(source);
	const home = deck && new Home(file, deck.zip);
	const report = new Set<LeftOutReason>();
	const maxBytes = deck ? undefined : MAX_TRANSFERRED_BYTES;
	const adopt = async (original: PptxElement): Promise<PptxElement | undefined> => {
		const element = deepCloneData(original);
		const from = element.relationshipSourcePath;
		const atHome = deck && from !== undefined && (await home?.has(element, from));
		if (atHome) await refreshUrls(element, source, deck);
		const adopted = atHome ? element : await adoptOne(element, source, file, report, maxBytes);
		if (adopted && !atHome) forgetPackage(adopted);
		if (adopted?.type !== 'group') return adopted;
		const children: PptxElement[] = [];
		for (const child of adopted.children) {
			const own = await adopt(child);
			if (own) children.push(own);
		}
		if (children.length === 0 && adopted.children.length > 0) return undefined;
		return { ...adopted, children };
	};
	const result: PptxElement[] = [];
	for (const element of elements) {
		const adopted = await adopt(element);
		if (adopted) result.push(adopted);
	}
	detachConnectors(result);
	return { elements: result, leftOut: [...report] };
}
