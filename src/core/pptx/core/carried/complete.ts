/**
 * Give the elements of a shared deck what the file of this page does not have of them, before a save
 * writes them.
 *
 * An element that somebody else read from their file names parts of that file. Here it gets those
 * parts as the text a pasted element brings (`format.ts`), taken from this file when it has the same
 * content, from the room, or from what the element itself shows; `place.ts` then checks them and puts
 * them into the package. An element whose parts are all in this file is left as it is. So is one of
 * which nobody has the part, when this file has another version of it.
 *
 * @module core/carried/complete
 */
import { encodeBase64 } from '../../../digest/base64';
import type { Relationship } from '../../../opc/relationships';
import { isPlainCarriedLink } from '../core/runtime/acting-content';
import { elementRelationshipIds } from '../core/runtime/element-relationship-ids';
import type { PptxElement } from '../types';
import { fetchUrlToBytes, parseDataUrlToBytes } from '../utils/data-url-utils';
import { inlineUrl } from './display';
import {
	CARRIED_FIELDS,
	readCarried,
	writeCarried,
	type CarriedLink,
	type CarriedPart,
	type CarriedRelation,
} from './format';
import type { ManifestPart, PartManifest } from './part-manifest';
import { forgetPackage } from './part-names';
import {
	elementLinks,
	foreignParts,
	forgetLinkIds,
	isNamedPicture,
	isShownWhole,
	shownPart,
	type ForeignPart,
	type OwnSource,
} from './shared-parts';
import { isEmbeddedFile, relationshipKind } from './part-kinds';
import { hasMacros, sharedPartName } from './source-parts';

const HYPERLINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

export interface PartSupply {
	/** What the room says about the slide part `source`. */
	manifest(source: string): PartManifest | undefined;
	/** The same about the file of this page. */
	own(source: string): Promise<OwnSource | undefined>;
	/** Whether this file has a part of that name. */
	has(part: string): boolean;
	/** A part of this file as the text of `SourceParts.text`. */
	ownText(digest: string): Promise<string | null | undefined>;
	/** The same from the room; `undefined` while it is not there. */
	roomText(digest: string): string | undefined;
	/** The URL a media token of the room stands for, once its bytes are here. */
	resolve(token: string): string | undefined;
}

type Fields = Record<string, unknown>;

async function bytesOf(url: string): Promise<Uint8Array | undefined> {
	const found =
		parseDataUrlToBytes(url) ??
		(await fetchUrlToBytes(url, { allowedSchemes: new Set(['blob:']) }));
	return found?.bytes.length ? found.bytes : undefined;
}

/** The carried text of one element while it is put together. */
class Assembly {
	readonly parts = new Map<string, CarriedPart>();
	readonly relations: CarriedRelation[] = [];
	readonly links: CarriedLink[] = [];
	/** A part or a link below one was left out: a file with macros, an address only its author has. */
	hasGaps = false;

	/**
	 * Add the part `id` leads to, whose names in the model are `names`, from its `text`. What acts
	 * outside the presentation is only taken when it is `own`, from the file of this page.
	 */
	addText(id: string, type: string, names: readonly string[], text: string, own: boolean): boolean {
		const read = readCarried(text);
		const root = read?.header.relations[0];
		if (!read || !root) return false;
		const renamed = new Map<string, string>();
		for (const name of read.parts.keys()) {
			const index = Number(/^p(\d{1,3})\./u.exec(name)?.[1] ?? NaN);
			const own = names[index];
			if (own === undefined || sharedPartName(index, own) !== name) return false;
			renamed.set(name, own);
		}
		const first = renamed.get(root.part);
		if (first === undefined || first !== names[0]) return false;
		const known = (relations: readonly CarriedRelation[]): CarriedRelation[] =>
			relations.flatMap((relation) => {
				const part = renamed.get(relation.part);
				return part === undefined ? [] : { ...relation, part };
			});
		for (const part of read.parts.values()) {
			const name = renamed.get(part.part)!;
			if (part.field || this.parts.has(name)) continue;
			if (!own && isEmbeddedFile(part.type)) {
				const bytes = parseDataUrlToBytes(`data:;base64,${part.data ?? ''}`)?.bytes;
				if (!bytes || hasMacros(name, bytes)) {
					if (name === first) return false;
					this.hasGaps = true;
					continue;
				}
			}
			this.parts.set(name, {
				...part,
				part: name,
				...(part.relations && { relations: known(part.relations) }),
			});
		}
		for (const link of read.header.links) {
			const from = link.from === undefined ? undefined : renamed.get(link.from);
			if (from === undefined) continue;
			if (own || isPlainCarriedLink(link)) this.links.push({ ...link, from });
			else this.hasGaps = true;
		}
		// A workbook that is too large for the text of its chart, for example.
		if (read.parts.size < names.length) this.hasGaps = true;
		this.relations.push({ id, type, part: first });
		return true;
	}

	/** Add the part `id` leads to from what `element` shows of it. */
	async addShown(id: string, type: string, name: string, element: PptxElement): Promise<boolean> {
		const shown = shownPart(element, name);
		if (!shown) return false;
		const bytes = await bytesOf(shown.url);
		if (!bytes) return false;
		if (isEmbeddedFile(type) && hasMacros(name, bytes)) {
			if (shown.field) delete (element as unknown as Fields)[shown.field];
			return false;
		}
		if (!this.parts.has(name))
			this.parts.set(name, {
				part: name,
				type,
				...(shown.field ? { field: shown.field } : { data: encodeBase64(bytes) }),
			});
		this.relations.push({ id, type, part: name });
		return true;
	}

	addLink(id: string, type: string, target: string): void {
		this.links.push({ id, type, target });
	}
}

export type Completed =
	/** Everything it names is with it now. */
	| 'complete'
	/** It stays with what this file has in the place of an embedded file: another version. */
	| 'own'
	/** Something nobody here has is missing, or only what is shown of it is there. */
	| 'incomplete';

/**
 * Take what stands in the element for files of the room out of its fields, and put the files in.
 * Returns whether nothing was lost by it: a field that shows a part is only a view of that part, which
 * can still come from the file or the room.
 */
function takeInFiles(element: PptxElement, supply: PartSupply): boolean {
	const fields = element as unknown as Fields;
	let whole = true;
	for (const field of CARRIED_FIELDS) {
		const token = fields[field];
		if (typeof token !== 'string' || !token.startsWith('ooxml-media:')) continue;
		const url = supply.resolve(token);
		if (url === undefined) {
			delete fields[field];
			const part = field.endsWith('Data') && fields[field.replace(/Data$/u, 'Path')];
			if (typeof part !== 'string' || element.relationshipSourcePath === undefined) whole = false;
		} else fields[field] = url;
	}
	return whole;
}

/**
 * Complete one element, a private copy; `undefined` when it needs nothing. A group's children are left
 * to the caller. Nothing is changed before the element is known to need something.
 */
export async function completeElement(
	element: PptxElement,
	supply: PartSupply,
): Promise<Completed | undefined> {
	const source = element.relationshipSourcePath;
	const hasFiles = takeInFiles(element, supply);
	const without = hasFiles ? undefined : 'incomplete';
	if (!source) return without;
	const links = elementLinks(element);
	const room = supply.manifest(source);
	if (isNamedPicture(element, room, (part) => supply.has(part))) return without;
	const own = await supply.own(source);
	const foreign = foreignParts(element, room, own, links);
	if (foreign.length === 0) return without;

	const assembly = new Assembly();
	let state: Completed = hasFiles ? 'complete' : 'incomplete';
	let chart: string | undefined;
	const taken = new Set<string>();
	const fromText = async (id: string, part: ManifestPart): Promise<boolean> => {
		const mine = await supply.ownText(part.digest);
		const text = mine ?? supply.roomText(part.digest);
		if (!text || !assembly.addText(id, part.type, part.names, text, !!mine)) return false;
		chart ??= part.chart;
		return true;
	};
	const add = async ({ id, part }: ForeignPart): Promise<boolean> => {
		if (!part) return false;
		const name = part.names[0]!;
		if (
			isShownWhole(name, part.type, element) &&
			(await assembly.addShown(id, part.type, name, element))
		)
			return true;
		if (await fromText(id, part)) return true;
		state = 'incomplete';
		return assembly.addShown(id, part.type, name, element);
	};
	for (const item of foreign) if (!item.isLink && (await add(item))) taken.add(item.id);
	if (taken.size === 0 && foreign.every(({ hasOwn }) => hasOwn))
		return foreign.some(({ part }) => part && isEmbeddedFile(part.type))
			? (without ?? 'own')
			: without;

	const lost: string[] = [];
	const isKnown = ({ target }: CarriedLink): boolean =>
		[...(own?.relationships.values() ?? [])].some(
			(link) => link.mode === 'External' && link.target === target,
		);
	for (const id of elementRelationshipIds(element)) {
		if (taken.has(id)) continue;
		const link = room?.links.get(id) ?? externalLink(own, id, !room);
		const target = links.targets.get(id);
		if (link) {
			const { type, target } = link;
			if (isPlainCarriedLink({ id, type, target }) || isKnown({ id, type, target }))
				assembly.addLink(id, type, target);
			// A save leaves such a click out by itself, and says so.
			else if (relationshipKind(type) !== 'hyperlink') lost.push(id);
		} else if (links.slides.has(id) || room?.slides.has(id)) continue;
		else if (target !== undefined) {
			if (target) assembly.addLink(id, HYPERLINK, target);
		} else {
			const item = foreign.find((other) => other.id === id);
			const mine = item && !item.hasOwn ? undefined : own?.manifest.parts.get(id);
			const names = item ? mine?.names : (room?.parts.get(id)?.names ?? mine?.names);
			if (!mine || !names || !(await fromText(id, { ...mine, names }))) lost.push(id);
		}
	}
	forgetLinkIds(element, (id) => links.slides.has(id) || room?.slides.has(id) === true);
	if (lost.length > 0) {
		state = 'incomplete';
		await holdFiles(element);
	}
	if (assembly.hasGaps) state = 'incomplete';
	forgetPackage(element);
	element.carriedParts = writeCarried(
		{
			v: 1,
			relations: assembly.relations,
			links: assembly.links,
			...(chart !== undefined && element.type === 'chart' && { chart }),
		},
		assembly.parts.values(),
	);
	return state;
}

function externalLink(own: OwnSource | undefined, id: string, isOwn: boolean) {
	const link: Relationship | undefined = isOwn ? own?.relationships.get(id) : undefined;
	return link?.mode === 'External' ? link : undefined;
}

/** What is made again without its part (`plain-element.ts`) is made from files the element holds. */
async function holdFiles(element: PptxElement): Promise<void> {
	const fields = element as unknown as Fields;
	for (const field of [...CARRIED_FIELDS, 'posterImage']) {
		const url = fields[field];
		if (typeof url !== 'string' || !url.startsWith('blob:')) continue;
		const inline = await inlineUrl(url);
		if (inline) fields[field] = inline;
	}
}
