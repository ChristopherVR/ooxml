// Property access for one storage of an Outlook message file ([MS-OXMSG] 2.1, 2.4): variable-length
// properties are `__substg1.0_<id><type>` streams, fixed-length ones are 16-byte entries of the
// `__properties_version1.0` stream after a header whose size depends on the storage's kind.

import type { Ole2DirectoryEntry, Ole2File } from '@christophervr/ole2/ole2-parser-types';
import { codePageLabel, decodeText } from './charsets';
import { trimEndOf } from './trim';

const STREAM = 2;
const PROPERTIES = '__PROPERTIES_VERSION1.0';
const FILETIME_EPOCH_MS = 11_644_473_600_000;

export const PT_STRING8 = 0x001e;
export const PT_UNICODE = 0x001f;
export const PT_BINARY = 0x0102;

/** Children of every storage, by the storage's path (upper case, `/`-joined). */
export type StorageIndex = Map<string, Ole2DirectoryEntry[]>;

export const pathKey = (path: readonly string[]): string => path.join('/').toUpperCase();

export function indexStorages(file: Ole2File): StorageIndex {
	const index: StorageIndex = new Map();
	for (const entry of file.entries) {
		if (!entry.path?.length) continue;
		const key = pathKey(entry.path.slice(0, -1));
		const list = index.get(key) ?? [];
		list.push(entry);
		index.set(key, list);
	}
	return index;
}

const hex4 = (value: number): string => value.toString(16).toUpperCase().padStart(4, '0');

export class MsgProperties {
	readonly #children: Map<string, Ole2DirectoryEntry>;
	readonly #fixed = new Map<number, { type: number; at: number }>();
	readonly #view: DataView | undefined;
	codePage: number | undefined;
	constructor(
		readonly file: Ole2File,
		readonly path: readonly string[],
		headerSize: number,
		index: StorageIndex,
	) {
		this.#children = new Map(
			(index.get(pathKey(path)) ?? []).map((entry) => [entry.name.toUpperCase(), entry]),
		);
		const stream = this.#stream(PROPERTIES);
		if (stream) {
			this.#view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
			for (let at = headerSize; at + 16 <= stream.length; at += 16)
				this.#fixed.set(this.#view.getUint16(at + 2, true), {
					type: this.#view.getUint16(at, true),
					at: at + 8,
				});
		}
	}
	/** The child storages whose names start with `prefix` (upper case), in name order. */
	storages(prefix: string): Ole2DirectoryEntry[] {
		return [...this.#children.values()]
			.filter((entry) => entry.type !== STREAM && entry.name.toUpperCase().startsWith(prefix))
			.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
	}
	has(name: string): boolean {
		return this.#children.has(name.toUpperCase());
	}
	#stream(name: string): Uint8Array | undefined {
		const entry = this.#children.get(name);
		if (!entry || entry.type !== STREAM) return undefined;
		return this.file.getStreamById(entry.id);
	}
	binary(id: number): Uint8Array | undefined {
		return this.#stream(`__SUBSTG1.0_${hex4(id)}${hex4(PT_BINARY)}`);
	}
	/** A string property, Unicode or 8-bit (decoded in the message's code page). */
	string(id: number): string | undefined {
		const unicode = this.#stream(`__SUBSTG1.0_${hex4(id)}${hex4(PT_UNICODE)}`);
		if (unicode) return trimEndOf(new TextDecoder('utf-16le').decode(unicode), '\0') || undefined;
		const ansi = this.#stream(`__SUBSTG1.0_${hex4(id)}${hex4(PT_STRING8)}`);
		if (!ansi) return undefined;
		const label = codePageLabel(this.codePage ?? 0);
		return trimEndOf(decodeText(ansi, label), '\0') || undefined;
	}
	/** A 32-bit integer (`PtypInteger32`) or boolean property. */
	int(id: number): number | undefined {
		const fixed = this.#fixed.get(id);
		if (!fixed || !this.#view || (fixed.type !== 0x0003 && fixed.type !== 0x000b)) return undefined;
		return this.#view.getInt32(fixed.at, true);
	}
	/** A `PtypTime` property (a FILETIME). */
	time(id: number): Date | undefined {
		const fixed = this.#fixed.get(id);
		if (!fixed || !this.#view || fixed.type !== 0x0040) return undefined;
		const low = this.#view.getUint32(fixed.at, true);
		const high = this.#view.getUint32(fixed.at + 4, true);
		if (!low && !high) return undefined;
		const ms = (high * 4_294_967_296 + low) / 10_000 - FILETIME_EPOCH_MS;
		const date = new Date(ms);
		return Number.isFinite(date.getTime()) ? date : undefined;
	}
}
