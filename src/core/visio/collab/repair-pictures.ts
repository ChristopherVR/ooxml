// The pictures of a shared drawing (repair.ts): a shape names a relationship of its page, that a
// path, and that the bytes. Two people can choose one id or one path at once, or remove what
// someone else starts to use; this keeps each shape showing the picture it was given.
import { REL_ID, type RoomMemory } from './memory';
import {
	dirName,
	isSharedMediaPath,
	parseRelationships,
	relativeTarget,
	resolveTarget,
} from './package';
import { resolveMedia } from './read-parts';
import { setAttr } from './read-shapes';
import { attrOf, escapeAttr } from './scan';
import {
	type BodyEntry,
	type MediaEntry,
	type ShapeEntry,
	type SharedDrawing,
	bodyEntry,
	cellEntry,
	mediaEntry,
	str,
} from './schema';
import { mediaKey } from './write-parts';

const RELS =
	'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

/** Puts back relationships and pictures that `shapes` (by `page/key`) name; see repair.ts. */
export function repairPictures(
	shared: SharedDrawing,
	memory: RoomMemory,
	shapes: ReadonlyMap<string, ShapeEntry>,
): void {
	const dir = dirName(str(shared.meta.get('pagesPath')) ?? '');
	const parsed = new Map<string, Map<string, string>>();
	/** The relationship `id` of a part, as text. */
	const find = (rels = '', id: string): string | undefined => {
		let byId = parsed.get(rels);
		if (!byId)
			parsed.set(rels, (byId = new Map(parseRelationships(rels).map((r) => [r.id, r.text]))));
		return byId.get(id);
	};
	const { media, renames } = resolveMedia(shared);
	const hashes = new Map(media.map((item) => [item.path, item.hash]));
	// By hash, by path in the package, and by the batch and path it was added with.
	const entries = new Map<string, MediaEntry>();
	for (const value of shared.media.values()) {
		const item = mediaEntry(value);
		for (const name of item ? [item.hash, `${item.b}|${item.path}`] : [])
			if (!entries.has(name)) entries.set(name, item!);
	}
	const at = new Map(media.map((item) => [item.path, mediaEntry(shared.media.get(item.key))]));
	const lost = new Map<string, MediaEntry>();
	for (const [, value] of memory.missing('media')) {
		const item = mediaEntry(value);
		if (item) lost.set(item.hash, item);
	}
	for (const { b } of shapes.values()) if (b !== undefined) memory.batches.add(b);
	/** The pictures that live shapes show. */
	const wanted = new Set<string | undefined>();
	const pathOf = (rel: string | undefined): string =>
		resolveTarget(dir, attrOf(rel ?? '', 'Target') ?? '');
	const seen: [cell: string, page: string, id: string][] = [];
	for (const [cell, value] of [...shared.cells]) {
		const [page, key, kind] = cell.split('/', 3) as [string, string, string];
		const entry = kind === 'x' && shapes.has(`${page}/${key}`) ? cellEntry(value) : undefined;
		const id = REL_ID.exec(entry?.xml ?? '')?.[2];
		const body = bodyEntry(shared.bodies.get(page));
		if (!entry || !body || id === undefined) continue;
		const meant = memory.meant.get(cell);
		const before = memory.seen.get(cell);
		seen.push([cell, page, id]);
		const now = find(body.rels, id);
		// What a released peer added tells by its batch: that of the shape and of the picture.
		const batch = shapes.get(`${page}/${key}`)!.b;
		const added = batch === undefined ? undefined : entries.get(`${batch}|${pathOf(now)}`);
		const guess = now && added && { id, text: now, hash: added.hash };
		const own = meant?.id === id ? meant : guess || (before?.id === id ? before : undefined);
		if (own?.hash !== undefined) wanted.add(own.hash);
		let text =
			now ??
			own?.text ??
			memory.bodies
				.get(page)
				?.map((version) => find(version.rels, id))
				.reverse()
				.find((found) => found !== undefined);
		// Two people added a relationship at once under one id, or a picture under one name, or a
		// new picture took the name of one that was removed: the page shows the other's picture.
		const path = pathOf(text);
		const final = renames.get(body.b ?? '')?.get(path) ?? path;
		const other = at.get(final);
		if (own?.hash !== undefined && other && own.hash !== hashes.get(final)) {
			// A picture that came without a shape of its own replaces the one that was there.
			const inserted = other.b !== undefined && memory.batches.has(other.b);
			const mine = entries.get(own.hash) ?? (inserted ? lost.get(own.hash) : undefined);
			if (mine) {
				const name = `${id}_${mine.hash.slice(0, 8)}`;
				const named = mine.path.replace(/(\.[^./]*)?$/, `-${mine.hash.slice(0, 8)}$1`);
				shared.media.set(mediaKey(mine.hash, named), { ...mine, path: named });
				text = setAttr(
					setAttr(own.text, 'Id', name),
					'Target',
					escapeAttr(relativeTarget(dir, named)),
				);
				memory.meant.set(cell, { id: name, text, hash: own.hash });
				const xml = entry.xml!.replace(REL_ID, (_all, head: string) => head + name);
				shared.cells.set(cell, { ...entry, xml });
				if (find(body.rels, name)) continue;
			} else {
				if (own === meant) memory.meant.set(cell, { ...own, hash: other.hash });
				if (now) continue;
			}
		} else if (now) continue;
		if (text === undefined) continue;
		const rels = body.rels ?? RELS;
		const close = rels.lastIndexOf('</');
		if (close >= 0)
			shared.bodies.set(page, { ...body, rels: rels.slice(0, close) + text + rels.slice(close) });
	}
	// Every picture a page or master names.
	const after = resolveMedia(shared);
	const paths = new Set(after.media.map((item) => item.path));
	const mastersDir = dirName(str(shared.meta.get('mastersPath')) ?? '');
	for (const [map, base] of [
		[shared.bodies, dir],
		[shared.masters, mastersDir],
	] as const)
		for (const value of map.values()) {
			const { b, rels } = (value ?? {}) as Partial<BodyEntry>;
			for (const rel of parseRelationships(str(rels))) {
				const path = resolveTarget(base, rel.target);
				if (rel.external || !isSharedMediaPath(path)) continue;
				if (paths.has(after.renames.get(b ?? '')?.get(path) ?? path)) continue;
				// Several pictures may have had this name: the one meant here, else the last one.
				const known = [
					...[...memory.missing('media')]
						.sort((x, y) => y[2] - x[2])
						.map(([, old]) => mediaEntry(old))
						.sort((x, y) => Number(wanted.has(y?.hash)) - Number(wanted.has(x?.hash))),
					...[...shared.media.values()].map(mediaEntry),
				];
				// A name made for two pictures under one name goes when one of them does.
				const hash = /-([0-9a-f]{8})(?:-\d+)?(?:\.[^./]*)?$/.exec(path)?.[1];
				const entry =
					known.find((item) => item?.path === path) ??
					known.find((item) => hash !== undefined && item?.hash.startsWith(hash));
				if (!entry) continue;
				shared.media.set(mediaKey(entry.hash, path), { ...entry, path });
				paths.add(path);
			}
		}
	for (const value of shared.media.values()) memory.put('blobs', mediaEntry(value)?.hash ?? '');
	const now = resolveMedia(shared);
	const shown = new Map(now.media.map((item) => [item.path, item.hash]));
	for (const [cell, page, id] of seen) {
		const body = bodyEntry(shared.bodies.get(page));
		const text = find(body?.rels, id);
		const path = pathOf(text);
		const hash = shown.get(now.renames.get(body?.b ?? '')?.get(path) ?? path);
		if (text !== undefined && hash !== undefined) memory.seen.set(cell, { id, text, hash });
	}
}
