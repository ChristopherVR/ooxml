// What this peer saw leave the room: the last value of each entry that was removed or replaced, by
// anyone. Yjs forgets it, yet it is needed to put back what the rest of the drawing still relies
// on (repair.ts) and to keep an edit of something just removed undoable. It is kept for as long as
// the drawing is shared: a peer that was offline can bring a use of a removed item at any time.
import * as Y from 'yjs';
import {
	bodyContent,
	bodyId,
	cellId,
	entryContent,
	masterScope,
	pageContent,
	pageId,
	shapeId,
	shellContent,
} from './baseline';
import type { DrawingKeys } from './keys';
import { type BodyEntry, type SharedDrawing, bodyEntry, shapeEntry } from './schema';
import { dirName, parseRelationships, resolveTarget } from './package';
import { attrOf } from './scan';
import type { DrawingSnapshot, ShapeSnapshot } from './snapshot';

export type Kind = Exclude<keyof SharedDrawing, 'dead'>;
/** The relationship a cell this peer wrote names, and the picture (its hash) it stands for. */
export interface Meant {
	id: string;
	text: string;
	hash: string | undefined;
}
export const REL_ID = /(\sr:\w+\s*=\s*["'])([^"']+)/;
/** A value and the transaction that removed it: what went together comes back together. */
interface Gone {
	value: unknown;
	at: number;
	/** A cell that left with its shape, or after it: nobody took it out of a shape they saw. */
	orphan?: boolean;
}

/** Page body versions kept: each may name its relationships in full, and a peer can send many. */
const MAX_VERSIONS = 200;

const ownerOf = (cell: string): string => cell.split('/', 2).join('/');

export class RoomMemory {
	#last = 0;
	readonly #times = new WeakMap<Y.Transaction, number>();
	readonly #kinds: Map<unknown, Kind>;
	readonly #gone = new Map<Kind, Map<string, Gone>>();
	/** Earlier versions of each page's body, newest last: their relationships may still be used. */
	readonly bodies = new Map<string, BodyEntry[]>();
	/** Cell -> what its author meant by the relationship id in it: two peers can pick one id. */
	readonly meant = new Map<string, Meant>();
	/** Cell -> what it showed when this peer last looked, whoever wrote it. */
	readonly seen = new Map<string, Meant>();
	/** The batches that wrote shapes: a picture of one of them was inserted, not replaced. */
	readonly batches = new Set<string>();
	/** Shape -> the master its author meant by the id in it: ids can change hands. */
	readonly masters = new Map<string, { id: string; key: string }>();
	/** Shape -> the master it showed when this peer last looked, and the record (`m`) it had. */
	readonly seenMasters = new Map<string, { id: string; key: string; m: string }>();
	/** Group (as `scope/key`) -> the shapes that were in it and were put elsewhere or removed. */
	readonly members = new Map<string, Set<string>>();

	constructor(private readonly shared: SharedDrawing) {
		const { dead: _dead, ...maps } = shared;
		this.#kinds = new Map(Object.entries(maps).map(([kind, map]) => [map, kind as Kind]));
		for (const kind of this.#kinds.values()) this.#gone.set(kind, new Map());
	}

	/** Notes what `transaction` removed so far; returns its place in the order of transactions. */
	record(transaction: Y.Transaction): number {
		const at = this.#times.get(transaction) ?? ++this.#last;
		this.#times.set(transaction, at);
		Y.iterateDeletedStructs(transaction, transaction.deleteSet, (item) => {
			if (!(item instanceof Y.Item) || !(item.content instanceof Y.ContentAny)) return;
			const kind = this.#kinds.get(item.parent);
			const key = item.parentSub;
			if (!kind || key === null) return;
			const value: unknown = item.content.arr.at(-1);
			const body = kind === 'bodies' ? bodyEntry(value) : undefined;
			if (body?.rels !== undefined) {
				const versions = this.bodies.get(key) ?? [];
				if (!versions.some((v) => v.rels === body.rels && v.b === body.b)) versions.push(body);
				if (versions.length > MAX_VERSIONS) versions.shift();
				this.bodies.set(key, versions);
			}
			const shape = kind === 'shapes' ? shapeEntry(value) : undefined;
			if (shape?.b !== undefined) this.batches.add(shape.b);
			const parent = shape?.parent;
			if (parent !== undefined) {
				const group = key.slice(0, key.indexOf('/') + 1) + parent;
				this.members.set(group, (this.members.get(group) ?? new Set()).add(key));
			}
			const map = item.parent as Y.Map<unknown>;
			// Only the newest value of a key, and not one that a write in between replaced.
			if (!map.has(key) && map._map.get(key) === item)
				this.#gone.get(kind)!.set(key, {
					value,
					at,
					orphan: kind === 'cells' && !this.shared.shapes.has(ownerOf(key)),
				});
		});
		return at;
	}

	/** The entries of `kind` that are gone from the room. */
	*missing(kind: Kind): Generator<[key: string, value: unknown, at: number]> {
		for (const [key, { value, at }] of this.#gone.get(kind)!)
			if (!this.shared[kind].has(key)) yield [key, value, at];
	}

	/** The value of an entry that is gone, if it left at `at` (default: whenever). */
	at(kind: Kind, key: string): Gone | undefined {
		return this.shared[kind].has(key) ? undefined : this.#gone.get(kind)!.get(key);
	}

	/** The missing cells that nobody took out of a shape they saw, with their shape. */
	*orphans(): Generator<[shape: string, cell: string]> {
		for (const [cell, { orphan }] of this.#gone.get('cells')!)
			if (orphan && !this.shared.cells.has(cell)) yield [ownerOf(cell), cell];
	}

	/** Puts an entry back; returns whether it was gone and is known. */
	put(kind: Kind, key: string): boolean {
		const gone = this.at(kind, key);
		if (gone) this.shared[kind].set(key, gone.value);
		return gone !== undefined;
	}

	/** Puts back an entry of `map` that the transaction `at` removed, as `value` when given. */
	refill(map: unknown, key: string, at: number, value?: unknown): void {
		const kind = this.#kinds.get(map);
		if (!kind || this.at(kind, key)?.at !== at) return;
		if (value === undefined) this.put(kind, key);
		else this.shared[kind].set(key, value);
	}

	/** Puts back what left together with `kind` `key`: the entries under `prefix` as well. */
	bring(kind: Kind, key: string, prefix: string, at = this.at(kind, key)?.at): boolean {
		if (at === undefined) return false;
		this.put(kind, key);
		for (const other of ['shapes', 'cells', 'connects', 'renum'] as const)
			for (const [name, , when] of [...this.missing(other)])
				if (when === at && (name === prefix || name.startsWith(`${prefix}/`)))
					this.put(other, name);
		return true;
	}

	/**
	 * Puts back what the person changed in `snapshot` although a collaborator removed it before that
	 * reached this editor. Written as is, the change would be an addition, and undoing it would
	 * leave a hole (a shape without its position) once the collaborator undoes the removal. Run it
	 * in a transaction that no undo history holds, before the change is written. Notes as well what
	 * the new shapes and cells mean by the master and relationship ids they name.
	 */
	restore(snapshot: DrawingSnapshot, keys: DrawingKeys): void {
		const put = (kind: Kind, key: string, id: string, content: () => string): void => {
			if (!this.at(kind, key)) return;
			const base = keys.known.get(id);
			if (base !== undefined && base !== content()) this.put(kind, key);
		};
		const shapes = (scope: string, list: readonly ShapeSnapshot[]): void => {
			for (const shape of list) {
				const full = `${scope}/${shape.key}`;
				put('shapes', full, shapeId(scope, shape.key), () => shellContent(shape));
				for (const { path, kind, text } of shape.pieces)
					put('cells', `${full}/${path}`, cellId(scope, shape.key, path), () =>
						entryContent(kind === 'leaf' ? { xml: text } : { open: text }),
					);
			}
		};
		const hashes = new Map(snapshot.media.map((item) => [item.path, item.hash]));
		for (const page of snapshot.pages) {
			const rels = parseRelationships(page.rels);
			for (const shape of page.shapes) {
				const id = attrOf(shape.open, 'Master');
				const master = snapshot.masters.find((m) => m.id === id);
				if (master && keys.known.get(shapeId(page.key, shape.key)) !== shellContent(shape))
					this.masters.set(`${page.key}/${shape.key}`, { id: master.id, key: master.key });
				for (const { path, text } of shape.pieces) {
					const id = path.startsWith('x/') ? REL_ID.exec(text)?.[2] : undefined;
					const rel = rels.find((r) => r.id === id);
					if (
						!rel ||
						keys.known.get(cellId(page.key, shape.key, path)) === entryContent({ xml: text })
					)
						continue;
					const hash = hashes.get(resolveTarget(dirName(page.path), rel.target));
					this.meant.set(`${page.key}/${shape.key}/${path}`, { id: rel.id, text: rel.text, hash });
				}
			}
			put('pages', page.key, pageId(page.key), () => pageContent(page));
			put('bodies', page.key, bodyId(page.key), () => bodyContent(page));
			shapes(page.key, page.shapes);
		}
		for (const master of snapshot.masters) shapes(masterScope(master.key), master.shapes);
	}
}
