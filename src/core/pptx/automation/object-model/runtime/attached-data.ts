/** Tags and custom XML a batch reads and changes, kept until the deck they belong to is saved. */
import type JSZip from 'jszip';

import {
	parseCustomXml,
	readCustomXmlParts,
	replaceCustomXmlPart,
	type OwnedCustomXmlPart,
} from '../../../../opc/custom-xml-parts';
import { createOfficeGuid } from '../../../../crypto/uuid';
import type { PptxTag } from '../../../index';
import { addOwnerCustomXml, removeOwnerCustomXml } from '../../package/owner-custom-xml';
import type { PartOwner } from '../../package/part-owner';
import { readOwnerTags, writeOwnerTags } from '../../package/owner-tags';
import type { SessionIds } from './session-ids';

/** What owns the data, by a key that outlives a save (a slide's part name may not). */
export interface DataOwner {
	kind: 'presentation' | 'slide' | 'part';
	/** The slide key or the part name; empty for the presentation. */
	key: string;
	shapeId?: string;
}

export interface CustomXmlEntry {
	/** The store id, or the part name of a part without one. */
	id: string;
	namespace: string;
	xml: string;
	/** The part in the package; absent for one this batch added. */
	item?: OwnedCustomXmlPart;
}

interface Pending<T> {
	owner: DataOwner;
	entries: T[];
	removed: T[];
	changed: Set<T>;
	dirty: boolean;
}

/** Finds an owner in a package; undefined for one the package does not have yet. */
export type OwnerLookup = (owner: DataOwner) => PartOwner | undefined;

const keyOf = ({ kind, key, shapeId }: DataOwner) => JSON.stringify([kind, key, shapeId ?? null]);
const pending = <T>(owner: DataOwner, entries: T[]): Pending<T> => ({
	owner,
	entries,
	removed: [],
	changed: new Set(),
	dirty: false,
});

export class AttachedData {
	readonly #tags = new Map<string, Pending<PptxTag>>();
	readonly #xml = new Map<string, Pending<CustomXmlEntry>>();

	constructor(
		private readonly zip: JSZip,
		private readonly lookup: OwnerLookup,
		private readonly ids: SessionIds,
	) {}

	get dirty(): boolean {
		return [...this.#tags.values(), ...this.#xml.values()].some((entry) => entry.dirty);
	}

	async tags(owner: DataOwner): Promise<Pending<PptxTag>> {
		const key = keyOf(owner);
		let found = this.#tags.get(key);
		if (!found) {
			const target = this.lookup(owner);
			found = pending(owner, target ? await readOwnerTags(this.zip, target) : []);
			this.#tags.set(key, found);
		}
		return found;
	}

	/** Adds a tag, or replaces the one with that key. Keys are stored in capitals. */
	async setTag(owner: DataOwner, key: string, value: string): Promise<void> {
		const list = await this.tags(owner);
		const name = key.toUpperCase();
		const existing = list.entries.find((tag) => tag.name.toUpperCase() === name);
		if (existing) existing.value = value;
		else list.entries.push({ name, value });
		list.dirty = true;
	}

	async deleteTag(owner: DataOwner, key: string): Promise<void> {
		const list = await this.tags(owner);
		const name = key.toUpperCase();
		const kept = list.entries.filter((tag) => tag.name.toUpperCase() !== name);
		if (kept.length === list.entries.length) return;
		list.entries = kept;
		list.dirty = true;
	}

	/** Drops the changes to the tags of a shape that is being deleted. */
	forgetTags(owner: DataOwner): void {
		this.#tags.delete(keyOf(owner));
	}

	async customXml(owner: DataOwner): Promise<Pending<CustomXmlEntry>> {
		const key = keyOf(owner);
		let found = this.#xml.get(key);
		if (!found) {
			const part = this.lookup(owner)?.part;
			const items = part === undefined ? [] : await readCustomXmlParts(this.zip, part);
			const entries = await Promise.all(
				items.map(async (item) => ({
					id: item.storeId ?? item.part,
					namespace: item.namespace,
					xml: (await this.zip.file(item.part)?.async('string')) ?? '',
					item,
				})),
			);
			found = pending(owner, entries);
			this.#xml.set(key, found);
		}
		return found;
	}

	/** The entry a script knows by `id`, also after it became a copy with another one. */
	findCustomXml(
		owner: DataOwner,
		entries: readonly CustomXmlEntry[],
		id: string,
	): CustomXmlEntry | undefined {
		for (const candidate of this.ids.customXmlIds(keyOf(owner), id)) {
			const entry = entries.find((part) => part.id === candidate);
			if (entry) return entry;
		}
		return undefined;
	}

	async addCustomXml(owner: DataOwner, xml: string): Promise<CustomXmlEntry> {
		const namespace = parseCustomXml(xml).namespaceURI ?? '';
		const list = await this.customXml(owner);
		const entry = { id: createOfficeGuid(), namespace, xml };
		list.entries.push(entry);
		list.dirty = true;
		return entry;
	}

	async setCustomXml(owner: DataOwner, entry: CustomXmlEntry, xml: string): Promise<void> {
		entry.namespace = parseCustomXml(xml).namespaceURI ?? '';
		entry.xml = xml;
		const list = await this.customXml(owner);
		list.changed.add(entry);
		list.dirty = true;
	}

	async deleteCustomXml(owner: DataOwner, entry: CustomXmlEntry): Promise<void> {
		const list = await this.customXml(owner);
		list.entries = list.entries.filter((candidate) => candidate !== entry);
		if (entry.item) list.removed.push(entry);
		list.dirty = true;
	}

	/** Writes the changes to the saved package. An owner the batch deleted takes its data along. */
	async writeTo(zip: JSZip, lookup: OwnerLookup): Promise<void> {
		for (const list of this.#tags.values()) {
			const target = list.dirty ? lookup(list.owner) : undefined;
			if (target) await writeOwnerTags(zip, target, list.entries);
		}
		for (const list of this.#xml.values()) {
			const target = list.dirty ? lookup(list.owner) : undefined;
			if (target) await this.#writeCustomXml(zip, target.part, list);
		}
	}

	async #writeCustomXml(zip: JSZip, part: string, list: Pending<CustomXmlEntry>): Promise<void> {
		// The save may have renumbered relationships, so parts are found again by their name.
		const items = new Map((await readCustomXmlParts(zip, part)).map((item) => [item.part, item]));
		const saved = (entry: CustomXmlEntry) => {
			const item = entry.item && items.get(entry.item.part);
			if (!item) throw new Error('The save lost a custom XML part the batch changed');
			return item;
		};
		for (const entry of list.removed) await removeOwnerCustomXml(zip, part, saved(entry));
		for (const entry of list.entries) {
			if (!entry.item) await addOwnerCustomXml(zip, part, entry.xml, entry.id);
			else if (list.changed.has(entry)) {
				const { storeId } = await replaceCustomXmlPart(zip, part, saved(entry), entry.xml);
				// One another owner uses too became a copy with an id of its own.
				if (storeId !== undefined && storeId !== entry.id)
					this.ids.renameCustomXml(keyOf(list.owner), entry.id, storeId);
			}
		}
	}
}
