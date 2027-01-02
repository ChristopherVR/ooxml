/**
 * Read the parts an element shows, with everything below them, out of the file it was copied from.
 *
 * @module core/carried/gather
 */
import { encodeBase64 } from '../../../digest/base64';
import { resolvePartPath, type Relationship } from '../../../opc/relationships';
import { normalizeStrictMarkup } from '../../../opc/strict-markup';
import { buildXml, NS, parseXml, type XmlDocument } from '../../../xml/index';
import type { LeftOutReason } from './detach';
import {
	isCarriedValue,
	MAX_CARRIED_LENGTH,
	MAX_HEADER_LENGTH,
	MAX_PARTS,
	MAX_RELATIONSHIPS,
	type CarriedField,
	type CarriedLink,
	type CarriedPart,
	type CarriedRelation,
} from './format';
import { mayLinkOut, partKind, plainType, relationshipKind } from './part-kinds';

/** A file, or what an element that was pasted before already carries. */
export interface PartReader {
	relationships(part: string): Promise<ReadonlyMap<string, Relationship>>;
	bytes(part: string): Promise<Uint8Array | undefined>;
}

/** A part, or something below it that it needs, cannot come along. */
class CannotCarry extends Error {
	constructor(readonly reason: LeftOutReason) {
		super();
	}
}

/** What was taken so far, with what the reader of the text (`format.ts`) counts. */
interface Branch {
	parts: Map<string, CarriedPart>;
	links: CarriedLink[];
	/** Characters of the whole text, and of its first line. */
	length: number;
	header: number;
	relationships: number;
}

const fork = (branch: Branch): Branch => ({
	...branch,
	parts: new Map(branch.parts),
	links: [...branch.links],
});

/** What a line or an entry of a list needs besides its values: signs, and longer part names. */
const EXTRA_LENGTH = 64;
/** Leaves room for the folder a carried part gets before its name. */
const MAX_NAME_LENGTH = 1024;
/** Characters of all the parts that are read for one element, those that stay behind included. */
const MAX_WORK = 4 * MAX_CARRIED_LENGTH;
const PART_WORK = 4096;

/** Nodes of a part that can go when what they name stays behind. */
const OPTIONAL_NODES: ReadonlySet<string> = new Set([
	'hlinkClick',
	'hlinkHover',
	'hlinkMouseOver',
	'snd',
	'externalData',
	'userShapes',
]);
const JUMP = /^ppaction:\/\/(?:hlinksldjump|customshow)/iu;

const isXml = (part: string): boolean => /\.xml$/iu.test(part);
const base64Length = (bytes: Uint8Array): number => Math.ceil(bytes.length / 3) * 4;

export class PartGatherer {
	#whole: Branch = { parts: new Map(), links: [], length: 0, header: 0, relationships: 0 };
	/** Parts that cannot come along, so that each is tried once however many lead to it. */
	readonly #failed = new Map<string, LeftOutReason>();
	#work = 0;
	/** Why something of the parts that came along stayed behind, such as the workbook of a chart. */
	readonly dropped = new Set<LeftOutReason>();

	/**
	 * `held` names the fields of the element that have the bytes of a part already; the text gets no
	 * longer than `maxLength`. With `verbatim` a part keeps its bytes: what it names that is not taken
	 * goes when the text is placed.
	 */
	constructor(
		private readonly reader: PartReader,
		private readonly held: ReadonlyMap<string, CarriedField>,
		private readonly maxLength = MAX_CARRIED_LENGTH,
		private readonly verbatim = false,
		private readonly kindOf: typeof partKind = partKind,
	) {}

	get parts(): ReadonlyMap<string, CarriedPart> {
		return this.#whole.parts;
	}

	/** The addresses outside the file; one without `from` is of the element itself. */
	get links(): readonly CarriedLink[] {
		return this.#whole.links;
	}

	/** Take a part the element names, and what it needs, along; or tell why nothing of it is taken. */
	async add(relation: CarriedRelation): Promise<LeftOutReason | undefined> {
		const branch = fork(this.#whole);
		const { part, type } = relation;
		try {
			this.#count(branch, relation, true);
			// Only a part the element names itself is looked up in its fields: the bytes there change
			// when it is edited, and a part further down has to stay what it is.
			await this.#gather(branch, part, type, this.held.get(part));
		} catch (error) {
			return reasonOf(error);
		}
		this.#whole = branch;
		return undefined;
	}

	/** Take an address the element names along; or tell why it cannot be. */
	addLink(link: CarriedLink): LeftOutReason | undefined {
		return this.#link(this.#whole, link);
	}

	#link(branch: Branch, link: CarriedLink): LeftOutReason | undefined {
		if (!mayLinkOut(link.type)) return 'part';
		try {
			this.#count(branch, link, true);
		} catch (error) {
			return reasonOf(error);
		}
		branch.links.push(link);
		return undefined;
	}

	/** Count an entry of a list, or refuse the one the reader of the text would refuse it for. */
	#count(branch: Branch, entry: CarriedLink | CarriedRelation, inHeader: boolean): void {
		const values = Object.values(entry) as unknown[];
		if (!values.every((value) => value === undefined || isCarriedValue(value)))
			throw new CannotCarry('part');
		const length = JSON.stringify(entry).length + EXTRA_LENGTH;
		if (
			branch.relationships >= MAX_RELATIONSHIPS ||
			branch.length + length > this.maxLength ||
			(inHeader && branch.header + length > MAX_HEADER_LENGTH)
		)
			throw new CannotCarry('size');
		branch.relationships += 1;
		branch.length += length;
		if (inHeader) branch.header += length;
	}

	async #gather(branch: Branch, part: string, type: string, field?: CarriedField): Promise<void> {
		const known = branch.parts.get(part);
		const kind = this.kindOf(type, part);
		if (!kind || part.length > MAX_NAME_LENGTH) throw new CannotCarry('part');
		if (known && this.kindOf(known.type, part)?.stem !== kind.stem) throw new CannotCarry('part');
		if (known) return;
		const key = `${relationshipKind(type)}\n${part}`;
		const failed = this.#failed.get(key);
		if (failed) throw new CannotCarry(failed);
		try {
			await this.#take(branch, part, type, field);
		} catch (error) {
			this.#failed.set(key, reasonOf(error));
			throw error;
		}
	}

	async #take(branch: Branch, part: string, type: string, field?: CarriedField): Promise<void> {
		const bytes = await this.reader.bytes(part);
		if (!bytes?.length) throw new CannotCarry('part');
		if (field && !isXml(part)) {
			this.#put(branch, { part, type, field });
			return;
		}
		// Checked first: a large workbook leaves the parts next to it their place.
		if (base64Length(bytes) > this.maxLength) throw new CannotCarry('size');
		this.#work += bytes.length + PART_WORK;
		if (this.#work > MAX_WORK) throw new CannotCarry('size');
		if (!isXml(part)) {
			this.#put(branch, { part, type }, bytes);
			return;
		}
		// Holds the name, so that a part that leads back to itself ends here, and the place of the
		// part, so that what is below it stays behind rather than the part.
		branch.parts.set(part, { part, type });
		const reserved = base64Length(bytes) + part.length + type.length + EXTRA_LENGTH;
		branch.length += reserved;
		if (branch.length > this.maxLength) throw new CannotCarry('size');
		const read = readXmlPart(bytes);
		const root = read?.document.documentElement.localName;
		if (!read || !this.kindOf(type, part, root ?? '')) throw new CannotCarry('part');
		const { relations, lost } = await this.#relations(branch, part);
		const changed = this.#clean(read.document, lost);
		branch.length -= reserved;
		this.#put(
			branch,
			{ part, type, ...(relations.length > 0 && { relations }) },
			!this.verbatim && (changed || read.normalized)
				? new TextEncoder().encode(buildXml(read.document))
				: bytes,
		);
	}

	#put(branch: Branch, entry: Omit<CarriedPart, 'data'>, bytes?: Uint8Array): void {
		branch.length += entry.part.length + entry.type.length + EXTRA_LENGTH;
		if (bytes) branch.length += base64Length(bytes);
		branch.parts.set(entry.part, { ...entry, ...(bytes && { data: encodeBase64(bytes) }) });
		if (branch.length > this.maxLength || branch.parts.size > MAX_PARTS)
			throw new CannotCarry('size');
	}

	async #relations(
		branch: Branch,
		part: string,
	): Promise<{ relations: CarriedRelation[]; lost: Set<string> }> {
		const relations: CarriedRelation[] = [];
		const lost = new Set<string>();
		for (const { id, type, target, mode } of (await this.reader.relationships(part)).values()) {
			const plain = plainType(type);
			let reason: LeftOutReason | undefined;
			if (mode === 'External') {
				reason = this.#link(branch, { from: part, id, type: plain, target });
			} else {
				const relation = { id, type: plain, part: resolvePartPath(part, target) };
				const inner = fork(branch);
				try {
					this.#count(inner, relation, false);
					await this.#gather(inner, relation.part, plain);
					Object.assign(branch, inner);
					relations.push(relation);
				} catch (error) {
					reason = relationshipKind(type) === 'slide' ? 'slideLink' : reasonOf(error);
				}
			}
			if (!reason) continue;
			this.dropped.add(reason);
			lost.add(id);
		}
		return { relations, lost };
	}

	#clean(document: XmlDocument, lost: ReadonlySet<string>): boolean {
		const removed = removeNodes(document, (id) => lost.has(id), isJump);
		if (!removed) throw new CannotCarry('part');
		if (removed.actions > 0) this.dropped.add('slideLink');
		return removed.count > 0;
	}
}

/** Why a part stays behind; anything else that went wrong is thrown on. */
function reasonOf(error: unknown): LeftOutReason {
	if (error instanceof CannotCarry) return error.reason;
	throw error;
}

const isJump = (action: string): boolean => JUMP.test(action);

/**
 * Take the nodes out of a part that name a relationship for which `isLost` holds, or that link with
 * an action for which `refuses` holds. `undefined` when the part means nothing without one of them.
 */
export function removeNodes(
	document: XmlDocument,
	isLost: (id: string) => boolean,
	refuses: (action: string) => boolean,
): { count: number; actions: number } | undefined {
	let count = 0;
	let actions = 0;
	for (const node of Array.from(document.getElementsByTagName('*'))) {
		const name = node.localName ?? '';
		const acts = name.startsWith('hlink') && refuses(node.getAttribute('action') ?? '');
		const lost = Array.from(node.attributes).some(
			(attribute) =>
				attribute.namespaceURI === NS.r && attribute.value !== '' && isLost(attribute.value),
		);
		if (!acts && !lost) continue;
		if (!OPTIONAL_NODES.has(name)) return undefined;
		node.parentNode?.removeChild(node);
		count += 1;
		if (acts) actions += 1;
	}
	return { count, actions };
}

/** The document of an XML part; `undefined` when it is none, or has a document type declaration. */
export function readXmlPart(
	bytes: Uint8Array,
): { document: XmlDocument; normalized: boolean } | undefined {
	try {
		const text = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
		const normal = normalizeStrictMarkup(text);
		return { document: parseXml(normal), normalized: normal !== text };
	} catch {
		return undefined;
	}
}
