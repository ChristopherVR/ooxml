/**
 * Read the parts an element shows, with everything below them, out of the file it was copied from.
 *
 * @module core/carried/gather
 */
import { encodeBase64 } from '../../../digest/base64';
import { resolvePartPath, type Relationship } from '../../../opc/relationships';
import { normalizeStrictMarkup } from '../../../opc/strict-markup';
import { buildXml, NS, parseXml, type XmlDocument } from '../../../xml/index';
import {
	MAX_CARRIED_LENGTH,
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

/** A part, or something below it, that is missing, too large or not of a kind that is carried. */
class CannotCarry extends Error {}

interface Branch {
	readonly parts: Map<string, CarriedPart>;
	readonly links: CarriedLink[];
	length: number;
}

/** What a JSON line needs besides the data itself. */
const LINE_LENGTH = 512;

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

export class PartGatherer {
	readonly #whole: Branch = { parts: new Map(), links: [], length: 0 };
	/** A link of a part led to a slide or custom show, and was taken out of the copy. */
	droppedJump = false;
	/** A part further down, such as the workbook of a chart, stayed behind. */
	droppedPart = false;

	/** `held` names the fields of the element that have the bytes of a part already. */
	constructor(
		private readonly reader: PartReader,
		private readonly held: ReadonlyMap<string, CarriedField>,
	) {}

	get parts(): ReadonlyMap<string, CarriedPart> {
		return this.#whole.parts;
	}

	get links(): readonly CarriedLink[] {
		return this.#whole.links;
	}

	/** Take `part` and what it needs along; false when that is not possible, and nothing is taken. */
	async add(part: string, type: string): Promise<boolean> {
		const branch: Branch = {
			parts: new Map(this.#whole.parts),
			links: [],
			length: this.#whole.length,
		};
		try {
			// Only a part the element names itself is looked up in its fields: the bytes there change
			// when it is edited, and a part further down has to stay what it is.
			await this.#gather(branch, part, plainType(type), this.held.get(part));
		} catch (error) {
			if (error instanceof CannotCarry) return false;
			throw error;
		}
		for (const [name, entry] of branch.parts) this.#whole.parts.set(name, entry);
		this.#whole.links.push(...branch.links);
		this.#whole.length = branch.length;
		return true;
	}

	async #gather(branch: Branch, part: string, type: string, field?: CarriedField): Promise<void> {
		const known = branch.parts.get(part);
		if (known) {
			if (partKind(known.type, part)?.stem !== partKind(type, part)?.stem) throw new CannotCarry();
			return;
		}
		if (!partKind(type, part)) throw new CannotCarry();
		const bytes = await this.reader.bytes(part);
		if (!bytes?.length) throw new CannotCarry();
		// Holds the name, so that a part that leads back to itself ends here.
		branch.parts.set(part, { part, type });
		if (!isXml(part)) {
			if (field) branch.parts.set(part, { part, type, field });
			else this.#put(branch, { part, type }, bytes);
			return;
		}
		const read = readXmlPart(bytes);
		const root = read?.document.documentElement.localName;
		if (!read || !partKind(type, part, root ?? '')) throw new CannotCarry();
		const { relations, lost } = await this.#relations(branch, part);
		const changed = this.#clean(read.document, lost);
		this.#put(
			branch,
			{ part, type, ...(relations.length > 0 && { relations }) },
			changed || read.normalized ? new TextEncoder().encode(buildXml(read.document)) : bytes,
		);
	}

	#put(branch: Branch, entry: Omit<CarriedPart, 'data'>, bytes: Uint8Array): void {
		branch.length += Math.ceil(bytes.length / 3) * 4 + LINE_LENGTH;
		if (branch.length > MAX_CARRIED_LENGTH) throw new CannotCarry();
		branch.parts.set(entry.part, { ...entry, data: encodeBase64(bytes) });
	}

	async #relations(
		branch: Branch,
		part: string,
	): Promise<{ relations: CarriedRelation[]; lost: Set<string> }> {
		const relations: CarriedRelation[] = [];
		const lost = new Set<string>();
		for (const { id, type, target, mode } of (await this.reader.relationships(part)).values()) {
			if (mode === 'External') {
				if (mayLinkOut(type)) branch.links.push({ from: part, id, type: plainType(type), target });
				else lost.add(id);
				continue;
			}
			const below = resolvePartPath(part, target);
			const inner: Branch = {
				parts: new Map(branch.parts),
				links: [...branch.links],
				length: branch.length,
			};
			try {
				await this.#gather(inner, below, plainType(type));
			} catch (error) {
				if (!(error instanceof CannotCarry)) throw error;
				if (relationshipKind(type) === 'slide') this.droppedJump = true;
				else this.droppedPart = true;
				lost.add(id);
				continue;
			}
			for (const [name, entry] of inner.parts) branch.parts.set(name, entry);
			branch.links.splice(0, branch.links.length, ...inner.links);
			branch.length = inner.length;
			relations.push({ id, type: plainType(type), part: below });
		}
		return { relations, lost };
	}

	#clean(document: XmlDocument, lost: ReadonlySet<string>): boolean {
		const removed = removeNodes(document, (id) => lost.has(id), isJump);
		if (!removed) throw new CannotCarry();
		this.droppedJump ||= removed.actions > 0;
		return removed.count > 0;
	}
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
