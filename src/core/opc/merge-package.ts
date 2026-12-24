// One of the three saved versions a merge reads: its parts, relationships and a digest of each.
import type JSZip from 'jszip';
import { sha256 } from '../digest/sha256';
import { decodeXmlPartText } from '../xml/decode';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { buildXml, parseXml } from '../xml/xml';
import { contentTypeForPart, parseContentTypes, type ContentTypes } from './content-types';
import { sameBytes } from './diff-packages';
import { MEDIA_TYPES_ITEM } from './part-names';
import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from './relationships';
import { openZip } from './zip-limits';

/** A relationship with the item it names; undefined for an external or a missing one. */
export interface PartLink extends Relationship {
	path: string | undefined;
}

const hex = (bytes: Uint8Array) =>
	Array.from(bytes.subarray(0, 12), (byte) => byte.toString(16).padStart(2, '0')).join('');
export const digestText = (text: string): string => hex(sha256(new TextEncoder().encode(text)));

/** Digests of the parts of several packages; equal content is read by the digest function once. */
export class PartDigests {
	readonly #bySize = new Map<number, { bytes: Uint8Array; digest: string }[]>();
	of(bytes: Uint8Array): string {
		const list = this.#bySize.get(bytes.length) ?? [];
		this.#bySize.set(bytes.length, list);
		const known = list.find((entry) => sameBytes(entry.bytes, bytes));
		if (known) return known.digest;
		const digest = hex(sha256(bytes));
		list.push({ bytes, digest });
		return digest;
	}
}

/** The part of a relationship type that says what it is, such as `slideLayout`. */
export const linkKind = (type: string): string => type.slice(type.lastIndexOf('/') + 1);

export class MergePackage {
	readonly zip: JSZip;
	readonly names: readonly string[];
	readonly types: ContentTypes;
	readonly #bytes: Map<string, Uint8Array>;
	readonly #digests: PartDigests;
	readonly #links = new Map<string, readonly PartLink[]>();
	readonly #texts = new Map<string, string>();
	readonly #docs = new Map<string, Document>();
	readonly #known = new Map<string, string>();
	/** The items whose XML the merge has changed, to give an id of its own to each thing. */
	readonly changed = new Set<string>();

	private constructor(zip: JSZip, bytes: Map<string, Uint8Array>, digests: PartDigests) {
		this.zip = zip;
		this.#bytes = bytes;
		this.#digests = digests;
		this.names = [...bytes.keys()].filter(
			(name) => name !== MEDIA_TYPES_ITEM && !name.endsWith('.rels'),
		);
		const types = bytes.get(MEDIA_TYPES_ITEM);
		this.types = parseContentTypes(types && decodeXmlPartText(types, true));
	}

	static async open(bytes: Uint8Array, digests: PartDigests): Promise<MergePackage> {
		const zip = await openZip(bytes, { label: 'Merge' });
		const parts = new Map<string, Uint8Array>();
		for (const name of Object.keys(zip.files))
			if (!zip.files[name]!.dir) parts.set(name, await zip.file(name)!.async('uint8array'));
		return new MergePackage(zip, parts, digests);
	}

	has(path: string): boolean {
		return this.#bytes.has(path);
	}
	bytes(path: string): Uint8Array {
		return this.#bytes.get(path)!;
	}
	/** Changes a part that is taken as it is, before the merge has compared it. */
	replace(path: string, bytes: Uint8Array): void {
		this.#bytes.set(path, bytes);
		this.zip.file(path, bytes);
	}
	type(path: string): string | undefined {
		return contentTypeForPart(this.types, path);
	}
	/** The relationships of an item, or of the package for ''. */
	links(path: string): readonly PartLink[] {
		const known = this.#links.get(path);
		if (known) return known;
		const item = this.#bytes.get(relationshipsPartFor(path));
		const links = [...parseRelationships(item && decodeXmlPartText(item, true)).values()].map(
			(link) => ({ ...link, path: this.#target(path, link) }),
		);
		this.#links.set(path, links);
		return links;
	}
	#target(owner: string, link: Relationship): string | undefined {
		if (link.mode === 'External') return undefined;
		const path = resolvePartPath(owner, link.target.split('#')[0] ?? '');
		if (this.has(path)) return path;
		try {
			const decoded = decodeURIComponent(path);
			return this.has(decoded) ? decoded : undefined;
		} catch {
			return undefined;
		}
	}
	/** The XML of a part, which the merge may change (then it is in `changed`). */
	doc(path: string): Document {
		const known = this.#docs.get(path);
		if (known) return known;
		const doc = parseXml(decodeXmlPartText(this.bytes(path), true), { warningsAsErrors: true });
		this.#docs.set(path, doc);
		return doc;
	}
	/** The XML of a part once its ids are settled. */
	xml(path: string): string {
		const known = this.#texts.get(path);
		if (known !== undefined) return known;
		const text = buildXml(this.doc(path));
		this.#texts.set(path, text);
		return text;
	}
	/**
	 * A digest of a part with everything only it leads to; `isShared` parts count by their name. Each
	 * part is read once, however many ways lead to it.
	 */
	digest(path: string, isShared: (path: string) => boolean): string {
		const known = this.#known.get(path);
		if (known) return known;
		const found = [path];
		const places = new Map([[path, 0]]);
		const placeOf = (link: PartLink): string | number => {
			if (link.path === undefined || isShared(link.path)) return link.target;
			if (!this.links(link.path).length) return this.#digests.of(this.bytes(link.path));
			const place = places.get(link.path) ?? found.push(link.path) - 1;
			places.set(link.path, place);
			return place;
		};
		const facts: unknown[] = [];
		for (const part of found)
			facts.push([
				this.#digests.of(this.bytes(part)),
				this.links(part).map((link) => [link.id, normalizeNamespaceUri(link.type), placeOf(link)]),
			]);
		const digest = this.links(path).length
			? digestText(JSON.stringify(facts))
			: this.#digests.of(this.bytes(path));
		this.#known.set(path, digest);
		return digest;
	}
}
