/**
 * collaboration-own-layouts.ts: the layouts of this page's file, by what they say
 * (`core/carried/layout-chain.ts`).
 */
import { type Relationship, resolvePartPath } from '../../../opc/relationships';
import { crc32 } from '../../../opc/zip-archive';
import { digestOf } from '../../core/carried/chart-digest';
import type { ElementCopySource } from '../../core/carried/copy-source';
import type { PartReader } from '../../core/carried/gather';
import {
	layoutId,
	type LayoutIds,
	type LayoutTexts,
	layoutTexts,
	masterId,
	masterPartOf,
} from '../../core/carried/layout-chain';
import { LAYOUT_PART, layoutNameOf } from '../../core/carried/shared-layout';
import { SourceFile } from '../../core/carried/source-file';
import { partRelsPath } from '../../core/utils/part-rels-path';

interface Known {
	/** The entries of the package the id comes from: a changed part is another entry. */
	readonly from: ReadonlyMap<string, object | undefined>;
	readonly id: string | undefined;
}

/** By the entry of the layout or master. */
const ids = new WeakMap<object, Map<string, Known>>();
const names = new WeakMap<object, Promise<string>>();

const MAX_BELOW = 100;

/** Notes which entries of the package are read. */
class NotedFile implements PartReader {
	readonly from = new Map<string, object | undefined>();

	constructor(
		private readonly file: SourceFile,
		private readonly files: ElementCopySource['files'],
	) {}

	bytes(part: string): Promise<Uint8Array | undefined> {
		this.from.set(part, this.files[part]);
		return this.file.bytes(part);
	}

	relationships(part: string): Promise<ReadonlyMap<string, Relationship>> {
		const name = partRelsPath(part);
		this.from.set(name, this.files[name]);
		return this.file.relationships(part);
	}
}

/** The bytes of a layout, its master, and what both lead to, whatever that is. */
async function bytesId(file: PartReader, layout: string): Promise<string | undefined> {
	const found: string[] = [];
	const add = async (part: string, depth: number): Promise<void> => {
		const bytes = await file.bytes(part).catch(() => undefined);
		found.push(bytes ? `${bytes.length} ${crc32(bytes)}` : '');
		if (depth === 0) return;
		const below = [...(await file.relationships(part)).values()].slice(0, MAX_BELOW);
		for (const { mode, target, type } of below) {
			const isLayout = type.endsWith('/slideLayout');
			if (mode === 'External') found.push(target);
			else if (!isLayout) await add(resolvePartPath(part, target), depth - 1);
		}
	};
	await add(layout, 2);
	return digestOf(found.join('\n')).slice(0, 32);
}

/** One state of the file. Later states go on with what is known of the parts that are the same. */
export class OwnLayouts {
	readonly #file: SourceFile;

	constructor(readonly source: ElementCopySource) {
		this.#file = new SourceFile(source);
	}

	has(part: string): boolean {
		const isLayout = LAYOUT_PART.test(part) || this.source.deck.layouts.has(part);
		return isLayout && Object.hasOwn(this.source.files, part);
	}

	parts(): string[] {
		return Object.keys(this.source.files).filter((part) => this.has(part));
	}

	#made: Promise<string> | undefined;

	/** See `LayoutEntry.made`; empty for a file that does not tell. */
	made(): Promise<string> {
		this.#made ??= this.#file.bytes('docProps/core.xml').then((bytes) => {
			const text = bytes ? new TextDecoder().decode(bytes) : '';
			const time = /<\w{1,20}:created\b[^>]{0,200}>([^<]{1,64})</u.exec(text)?.[1];
			return time === undefined ? '' : digestOf(time).slice(0, 32);
		});
		return this.#made;
	}

	nameOf(part: string): Promise<string> {
		const entry = this.source.files[part];
		let name = names.get(entry);
		if (!name) names.set(entry, (name = layoutNameOf(this.source.files, part)));
		return name;
	}

	async #idOf(
		part: string,
		key: string,
		read: (file: PartReader) => Promise<string | undefined>,
	): Promise<string | undefined> {
		const entry = Object.hasOwn(this.source.files, part) ? this.source.files[part] : undefined;
		if (!entry) return undefined;
		const known = ids.get(entry) ?? new Map<string, Known>();
		ids.set(entry, known);
		const before = known.get(key);
		if (before && [...before.from].every(([name, from]) => this.source.files[name] === from))
			return before.id;
		const file = new NotedFile(this.#file, this.source.files);
		const id = await read(file);
		known.set(key, { from: file.from, id });
		return id;
	}

	/**
	 * What the layout `part` is now. One that cannot be sent to anybody has no master, and is known by
	 * the bytes of its parts. `undefined` when the file has no such part.
	 */
	idsOf(part: string): Promise<LayoutIds | undefined> {
		let found = this.#ids.get(part);
		if (!found) this.#ids.set(part, (found = this.#readIds(part)));
		return found;
	}

	readonly #ids = new Map<string, Promise<LayoutIds | undefined>>();

	async #readIds(part: string): Promise<LayoutIds | undefined> {
		if (!Object.hasOwn(this.source.files, part)) return undefined;
		const masterPart = this.has(part) ? await masterPartOf(this.#file, part) : undefined;
		const master = masterPart && (await this.masterIdOf(masterPart));
		const shared =
			master && (await this.#idOf(part, master, (file) => layoutId(file, part, master)));
		const layout = shared || (await this.#idOf(part, 'bytes', (file) => bytesId(file, part)));
		if (!layout) return undefined;
		this.remember(part, layout);
		return { layout, master: (shared && master) || '' };
	}

	/** `part` is the layout with that id for as long as the deck is open, whatever becomes of it. */
	remember(part: string, id: string): void {
		const { layouts } = this.source.deck;
		layouts.set(part, (layouts.get(part) ?? new Set()).add(id));
	}

	masterIdOf(part: string): Promise<string | undefined> {
		return this.#idOf(part, '', (file) => masterId(file, part));
	}

	/** Whether `part` is, or was before it was edited here, one of `wanted`. */
	async isOneOf(part: string, wanted: readonly LayoutIds[]): Promise<boolean> {
		await this.idsOf(part);
		const all = this.source.deck.layouts.get(part);
		return wanted.some(({ layout }) => all?.has(layout));
	}

	#masters: Promise<Set<string | undefined>> | undefined;

	async hasMaster(id: string): Promise<boolean> {
		const parts = Object.keys(this.source.files);
		this.#masters ??= Promise.all(
			parts
				.filter((part) => /^ppt\/slideMasters\/[^/]+\.xml$/u.test(part))
				.map((part) => this.masterIdOf(part)),
		).then((found) => new Set(found));
		return (await this.#masters).has(id);
	}

	/** A layout by its id, or by that of its master, as far as they were looked at. */
	readonly #byId = new Map<string, string>();
	#unread: string[] | undefined;

	/** The layout with that id, or one on the master with that id, as it is sent. */
	async textsOf(id: string): Promise<LayoutTexts | undefined> {
		// Those that came up before first: most layouts of a file are on no slide.
		const { layouts } = this.source.deck;
		this.#unread ??= [...new Set([...layouts.keys(), ...this.parts()])].reverse();
		while (!this.#byId.has(id)) {
			const part = this.#unread.pop();
			if (part === undefined) return undefined;
			const { layout, master } = (await this.idsOf(part)) ?? {};
			for (const own of master ? [layout!, master] : [])
				if (!this.#byId.has(own)) this.#byId.set(own, part);
		}
		return layoutTexts(this.#file, this.#byId.get(id)!);
	}
}

const states = new WeakMap<ElementCopySource, OwnLayouts>();

/** The same object for the same state, which goes on with what it has found. */
export function ownLayoutsOf(source: ElementCopySource): OwnLayouts {
	let own = states.get(source);
	if (!own) states.set(source, (own = new OwnLayouts(source)));
	return own;
}
