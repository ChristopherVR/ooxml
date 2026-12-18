// A peer can change something a collaborator has just removed, before that removal reaches its
// editor. Written as is, the change would be an addition to the room, so undoing it would leave a
// hole (a shape without its position) once the collaborator undoes the removal. Instead the
// removed value goes back first, in a transaction of its own that no undo history holds; the
// change then replaces it and its undo brings it back. A removed shape or page stays hidden by
// its tombstone throughout.
import type * as Y from 'yjs';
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
import type { SharedDrawing } from './schema';
import type { DrawingSnapshot, ShapeSnapshot } from './snapshot';

type Kind = 'pages' | 'bodies' | 'shapes' | 'cells';
const KINDS: readonly Kind[] = ['pages', 'bodies', 'shapes', 'cells'];

export interface RemovedEntries {
	/** The entries removed so far; hand them to `forget` once the editor shows their removal. */
	seen(): string[];
	forget(seen: readonly string[]): void;
	/** Puts back what the person changed in `snapshot` and the room no longer holds. */
	restore(snapshot: DrawingSnapshot, keys: DrawingKeys): void;
	dispose(): void;
}

/** Collects the entries that transactions other than those `ignore` names remove from `shared`. */
export function watchRemoved(
	shared: SharedDrawing,
	ignore: (origin: unknown) => boolean,
): RemovedEntries {
	const removed = new Map<string, unknown>();
	const stops = KINDS.map((kind) => {
		const map = shared[kind];
		const observer = (event: Y.YMapEvent<unknown>, transaction: Y.Transaction): void => {
			if (ignore(transaction.origin)) return;
			for (const [key, change] of event.changes.keys)
				if (change.action === 'delete') removed.set(`${kind}:${key}`, change.oldValue);
		};
		map.observe(observer);
		return () => map.unobserve(observer);
	});
	return {
		seen: () => [...removed.keys()],
		forget: (seen) => {
			for (const key of seen) removed.delete(key);
		},
		restore: (snapshot, keys) => {
			if (!removed.size) return;
			const put = (kind: Kind, key: string, id: string, content: () => string): void => {
				const old = removed.get(`${kind}:${key}`);
				if (old === undefined || shared[kind].has(key)) return;
				const base = keys.known.get(id);
				if (base !== undefined && base !== content()) shared[kind].set(key, old);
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
			for (const page of snapshot.pages) {
				put('pages', page.key, pageId(page.key), () => pageContent(page));
				put('bodies', page.key, bodyId(page.key), () => bodyContent(page));
				shapes(page.key, page.shapes);
			}
			for (const master of snapshot.masters) shapes(masterScope(master.key), master.shapes);
		},
		dispose: () => {
			for (const stop of stops) stop();
		},
	};
}
