// Reads one version of a drawing into the entries that a merge compares (merge-model.ts).
import { masterScope } from './baseline';
import { findLocal } from './comments';
import type { DrawingKeys } from './keys';
import { type Entries, type Side, keyOf } from './merge-model';
import { PartReader, type PartStore } from './merge-parts';
import { readDocument } from './merge-read-document';
import { VersionReader } from './merge-reader';
import { CONTENT_TYPES, decoder, isLocalOnlyPart } from './package';
import { setAttr } from './read-shapes';
import { attrOf, openOf, scanContainer } from './scan';
import { type DrawingSnapshot, type Layout, readLayout, readZip, zipText } from './snapshot';
import { groupPositions } from './write-shapes';

/** The names of what the other version added, which this one may not give to something else. */
export interface Taken {
	/** Name of each page, master and style, by node. */
	names: ReadonlyMap<string, string>;
	/** Text of each style (without its number) that was added, by node. */
	styles: ReadonlyMap<string, string>;
	/** Layers added to each page or master: row by name. */
	layers: ReadonlyMap<string, ReadonlyMap<string, string>>;
}

export interface Version extends Taken {
	side: Side;
	entries: Entries;
	snapshot: DrawingSnapshot;
	keys: DrawingKeys;
	layout: Layout;
	parts: PartReader;
	/** The content types part, complete. */
	types: string;
	/** Window settings and thumbnails: they go with one version, unasked. */
	local: ReadonlyMap<string, Uint8Array>;
	/** Text around the lists that are merged item by item: by the path of the part. */
	frames: Map<string, string>;
	/** The parts that are read entry by entry, by what they are. */
	known: Map<string, string>;
}

/** Reads `snapshot`. `other` is the version whose additions keep their names and numbers. */
export async function readVersion(
	side: Side,
	bytes: Uint8Array,
	snapshot: DrawingSnapshot,
	keys: DrawingKeys,
	store: PartStore,
	base?: Version,
	other?: Version,
): Promise<Version> {
	const zip = await readZip(bytes);
	const layout = (await readLayout(zip))!;
	const types = (await zipText(zip, CONTENT_TYPES)) ?? '';
	const files = new Map(snapshot.parts);
	const media = new Map(snapshot.media.map((item) => [item.path, item]));
	for (const { path, data } of snapshot.media) files.set(path, data);
	const parts = new PartReader(
		files,
		types,
		(path) => {
			const item = media.get(path);
			return item && { type: item.ct, byDefault: item.d };
		},
		store,
	);
	const local = new Map<string, Uint8Array>();
	for (const path of Object.keys(zip.files))
		if (!zip.files[path]!.dir && isLocalOnlyPart(path))
			local.set(path, await zip.file(path)!.async('uint8array'));
	const reader = new VersionReader(side, snapshot, keys, layout, parts, base, other);
	const document = decoder.decode(files.get(layout.documentPath) ?? new Uint8Array());
	const styles = scanContainer(document, 'StyleSheets');
	for (const span of styles?.children ?? []) {
		const open = document.slice(span.start, span.openEnd);
		const id = attrOf(open, 'ID');
		if (id === undefined) continue;
		const text = setAttr(document.slice(span.start, span.end), 'ID', '');
		reader.reserve(reader.addStyle(id, text), open);
	}
	for (const page of snapshot.pages) reader.reserve(page.key, openOf(page.xml));
	for (const master of snapshot.masters)
		reader.reserve(masterScope(master.key), openOf(master.xml));
	placeList(
		reader,
		snapshot.pages.map((page) => page.key),
	);
	placeList(
		reader,
		snapshot.masters.map((master) => masterScope(master.key)),
	);
	for (const page of snapshot.pages) reader.scope(page.key, page, 'Page');
	for (const master of snapshot.masters)
		reader.scope(
			masterScope(master.key),
			{ ...master, shell: decoder.decode(master.part) },
			'Master',
		);
	readDocument(reader, document, findLocal(keys));
	const { entries, names, styles: added, layers, frames, known } = reader;
	return {
		side,
		entries,
		names,
		styles: added,
		layers,
		frames,
		known,
		snapshot,
		keys,
		layout,
		parts,
		types,
		local,
	};
}

/** The places of the pages, or masters, among those of the opened file. */
function placeList(reader: VersionReader, nodes: readonly string[]): void {
	const before = (node: string): number | undefined => {
		const pos = reader.base?.entries.get(keyOf(node, '#pos'));
		return typeof pos === 'number' ? pos : undefined;
	};
	for (const [node, pos] of groupPositions(
		nodes.map((key) => ({ key, group: '' })),
		before,
		before,
	))
		reader.set(node, '#pos', pos);
}
