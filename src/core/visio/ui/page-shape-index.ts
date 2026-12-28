import type { VisioConnection, VisioLayer, VisioPage, VisioShape } from '../model';
import { visioPlainShape } from './data-graphic-plain';

export interface SubShapeEntry {
	readonly top: VisioShape;
	readonly node: VisioShape;
}

export interface PageShapeIndex {
	readonly shapesRef: readonly VisioShape[];
	readonly shapesLen: number;
	readonly layersRef: readonly VisioLayer[] | undefined;
	readonly layersLen: number;
	readonly connectorsRef: readonly VisioConnection[];
	readonly connectorsLen: number;
	/** Top-level shapes by ID, without a data graphic's callouts; `null` marks a duplicate ID. */
	readonly uniqueTop: ReadonlyMap<string, VisioShape | null>;
	/** First top-level shape by ID (as `page.shapes.find`), without a data graphic's callouts. */
	readonly firstTop: ReadonlyMap<string, VisioShape>;
	/** Layers by ID (matches `page.layers?.find`). */
	readonly layersById: ReadonlyMap<string, VisioLayer>;
	/** Lazily built sub-shape index (descendants of top-level shapes). */
	subShapes?: ReadonlyMap<string, SubShapeEntry>;
	/** Lazily built connectors grouped by `fromShapeId`. */
	connectorsByFrom?: ReadonlyMap<string, readonly VisioConnection[]>;
	/** Lazily built connectors grouped by `toShapeId`. */
	connectorsByTo?: ReadonlyMap<string, readonly VisioConnection[]>;
}

const pageCache = new WeakMap<VisioPage, PageShapeIndex>();

/** O(1) lookup tables for a page, rebuilt automatically if its arrays are replaced or resized. */
export function pageShapeIndex(page: VisioPage): PageShapeIndex {
	const cached = pageCache.get(page);
	const layersLen = page.layers?.length ?? 0;
	if (
		cached &&
		cached.shapesRef === page.shapes &&
		cached.shapesLen === page.shapes.length &&
		cached.layersRef === page.layers &&
		cached.layersLen === layersLen &&
		cached.connectorsRef === page.connectors &&
		cached.connectorsLen === page.connectors.length
	) {
		return cached;
	}
	const uniqueTop = new Map<string, VisioShape | null>();
	const firstTop = new Map<string, VisioShape>();
	for (let i = 0; i < page.shapes.length; i++) {
		const shape = visioPlainShape(page.shapes[i]!);
		if (firstTop.has(shape.id)) {
			uniqueTop.set(shape.id, null);
		} else {
			firstTop.set(shape.id, shape);
			uniqueTop.set(shape.id, shape);
		}
	}
	const layersById = new Map<string, VisioLayer>();
	if (page.layers) {
		for (let i = 0; i < page.layers.length; i++) {
			const layer = page.layers[i]!;
			if (!layersById.has(layer.id)) layersById.set(layer.id, layer);
		}
	}
	const entry: PageShapeIndex = {
		shapesRef: page.shapes,
		shapesLen: page.shapes.length,
		layersRef: page.layers,
		layersLen,
		connectorsRef: page.connectors,
		connectorsLen: page.connectors.length,
		uniqueTop,
		firstTop,
		layersById,
	};
	pageCache.set(page, entry);
	return entry;
}

/** Unique top-level shape with `id`; returns `undefined` if missing or duplicated. */
export function uniqueTopShape(page: VisioPage, id: string): VisioShape | undefined {
	const found = pageShapeIndex(page).uniqueTop.get(id);
	return found ?? undefined;
}

/** First top-level shape with `id` (matches `page.shapes.find`). */
export function topShapeById(page: VisioPage, id: string): VisioShape | undefined {
	return pageShapeIndex(page).firstTop.get(id);
}

/** True when any layer ID on `shape` is missing or locked (`locked !== false`). */
export function hasLockedLayer(page: VisioPage, shape: VisioShape): boolean {
	if (!shape.layerIds?.length) return false;
	const { layersById } = pageShapeIndex(page);
	for (let i = 0; i < shape.layerIds.length; i++) {
		if (layersById.get(shape.layerIds[i]!)?.locked !== false) return true;
	}
	return false;
}

/** First descendant sub-shape with `id` and its owning top-level shape (undefined if top-level). */
export function subShapeEntry(page: VisioPage, id: string): SubShapeEntry | undefined {
	const index = pageShapeIndex(page);
	if (index.firstTop.has(id)) return undefined;
	if (!index.subShapes) {
		const map = new Map<string, SubShapeEntry>();
		for (const top of page.shapes) {
			if (!top.children.length) continue;
			const pending = [...top.children];
			for (let count = 0; pending.length && count < 10_000; ++count) {
				const node = pending.pop()!;
				if (!map.has(node.id)) map.set(node.id, { top, node });
				for (let i = 0; i < node.children.length; i++) pending.push(node.children[i]!);
			}
		}
		index.subShapes = map;
	}
	return index.subShapes.get(id);
}

/** Connectors whose `fromShapeId === id`, indexed lazily per page. */
export function connectorsFromShape(page: VisioPage, id: string): readonly VisioConnection[] {
	const index = pageShapeIndex(page);
	if (!index.connectorsByFrom) {
		const map = new Map<string, VisioConnection[]>();
		for (let i = 0; i < page.connectors.length; i++) {
			const row = page.connectors[i]!;
			let list = map.get(row.fromShapeId);
			if (!list) {
				list = [];
				map.set(row.fromShapeId, list);
			}
			list.push(row);
		}
		index.connectorsByFrom = map;
	}
	return index.connectorsByFrom.get(id) ?? EMPTY_CONNECTORS;
}

/** Connectors whose `toShapeId === id`, indexed lazily per page. */
export function connectorsToShape(page: VisioPage, id: string): readonly VisioConnection[] {
	const index = pageShapeIndex(page);
	if (!index.connectorsByTo) {
		const map = new Map<string, VisioConnection[]>();
		for (let i = 0; i < page.connectors.length; i++) {
			const row = page.connectors[i]!;
			let list = map.get(row.toShapeId);
			if (!list) {
				list = [];
				map.set(row.toShapeId, list);
			}
			list.push(row);
		}
		index.connectorsByTo = map;
	}
	return index.connectorsByTo.get(id) ?? EMPTY_CONNECTORS;
}

const EMPTY_CONNECTORS: readonly VisioConnection[] = [];
