/**
 * Merging the connections of a SmartArt model into the `dgm:cxnLst` of its data part.
 *
 * @module smartart-connection-merge
 */
import type { XmlObject } from '../../types';
import type { PptxSmartArtConnection } from '../../types/smart-art';
import { applySmartArtConnectionAttributes } from '../../utils/smartart-data-model-attributes';
import { newSmartArtGuid } from './smartart-xml-builders';

/**
 * Normalise a connection `@_type` for identity matching. `parOf` is the
 * schema default when `@_type` is omitted (real PowerPoint files always omit
 * it for parent/child edges), but the in-memory node-ops helpers
 * (`diagram/edit/node-ops.ts`) stamp new parent/child connections with an
 * explicit `type: 'parOf'`. Without this normalisation those connections
 * never match their on-disk counterpart by identity.
 */
function normalizeConnType(type: string | undefined): string {
	return type && type !== 'parOf' ? type : '';
}

/** Build a lookup key identifying a connection's identity for merge matching. */
function connectionKey(conn: {
	srcId: string;
	destId: string;
	type?: string | undefined;
	srcOrd?: number | undefined;
	destOrd?: number | undefined;
}): string {
	return [
		conn.srcId,
		conn.destId,
		normalizeConnType(conn.type),
		conn.srcOrd ?? '',
		conn.destOrd ?? '',
	].join(' ');
}

const text = (value: unknown): string => String(value ?? '').trim();
const isParentEdge = (cxn: XmlObject): boolean => normalizeConnType(text(cxn['@_type'])) === '';

function xmlKey(cxn: XmlObject): string {
	const ordinal = (value: unknown): number | undefined => {
		const parsed = parseInt(text(value), 10);
		return Number.isFinite(parsed) ? parsed : undefined;
	};
	return connectionKey({
		srcId: text(cxn['@_srcId']),
		destId: text(cxn['@_destId']),
		type: text(cxn['@_type']) || undefined,
		srcOrd: ordinal(cxn['@_srcOrd']),
		destOrd: ordinal(cxn['@_destOrd']),
	});
}

function applyOrder(cxn: XmlObject, conn: PptxSmartArtConnection): void {
	if (conn.srcOrd !== undefined) cxn['@_srcOrd'] = String(conn.srcOrd);
	if (conn.destOrd !== undefined) cxn['@_destOrd'] = String(conn.destOrd);
}

/**
 * Surgically merge in-memory connections into the EXISTING parsed `dgm:cxn` list, preserving each
 * connection's `@_modelId` (required per ECMA-376, `CT_Connection`) and every other attribute.
 *
 * - A connection matches by `modelId`, else by its ends, type and order. A parent edge the model
 *   made anew for a node (a node moved to another parent) takes over the edge the part has for that
 *   node, with its transitions, as a node keeps its transitions when it moves.
 * - The parent edges are the model's: one it no longer has is dropped.
 * - The part owns every other connection. Presentation edges and unknown kinds stay, also those a
 *   save added after the model was read, and with `pointIds` (the points of the part) an edge of
 *   the model to a point that is gone is not written back.
 *
 * Only a connection without a counterpart gets a new `modelId`.
 */
export function mergeSmartArtConnectionXml(
	existingCxns: XmlObject[],
	connections: PptxSmartArtConnection[],
	guid: () => string = newSmartArtGuid,
	pointIds?: ReadonlySet<string>,
): XmlObject[] {
	const existing = existingCxns.filter((cxn) => cxn && typeof cxn === 'object');
	/** The connections of each key in file order, and how many of them are taken. */
	const byKey = new Map<string, { cxns: XmlObject[]; next: number }>();
	const byModelId = new Map<string, XmlObject>();
	const parentEdges = new Map<string, XmlObject>();
	for (const cxn of existing) {
		const modelId = text(cxn['@_modelId']);
		if (modelId) byModelId.set(modelId, cxn);
		const key = xmlKey(cxn);
		const same = byKey.get(key);
		if (same) same.cxns.push(cxn);
		else byKey.set(key, { cxns: [cxn], next: 0 });
		if (isParentEdge(cxn)) parentEdges.set(text(cxn['@_destId']), cxn);
	}
	const named = new Set(connections.flatMap(({ modelId }) => (modelId ? [modelId] : [])));
	const used = new Set<XmlObject>();
	const take = (cxn: XmlObject | undefined): XmlObject | undefined => {
		if (!cxn || used.has(cxn)) return undefined;
		used.add(cxn);
		return cxn;
	};

	const takeByKey = (key: string): XmlObject | undefined => {
		const same = byKey.get(key);
		if (!same) return undefined;
		while (used.has(same.cxns[same.next]!)) same.next++;
		return take(same.cxns[same.next]);
	};

	const merged = connections.flatMap((conn): XmlObject[] => {
		const isParent = normalizeConnType(conn.type) === '';
		const key = connectionKey({ srcId: conn.sourceId, ...conn });
		const match = take(conn.modelId ? byModelId.get(conn.modelId) : undefined) ?? takeByKey(key);
		const known = !pointIds || (pointIds.has(conn.sourceId) && pointIds.has(conn.destId));
		if (match) {
			if (isParent || known) applySmartArtConnectionAttributes(match, conn, guid);
			if (isParent) applyOrder(match, conn);
			return [match];
		}
		const moved = isParent ? parentEdges.get(conn.destId) : undefined;
		if (moved && !conn.modelId && !named.has(text(moved['@_modelId'])) && take(moved)) {
			applySmartArtConnectionAttributes(moved, conn, guid);
			applyOrder(moved, conn);
			return [moved];
		}
		if (!isParent && !known) return [];
		const cxnNode: XmlObject = {};
		applySmartArtConnectionAttributes(cxnNode, conn, guid);
		if (conn.type) cxnNode['@_type'] = conn.type;
		applyOrder(cxnNode, conn);
		return [cxnNode];
	});
	return [...merged, ...existing.filter((cxn) => !isParentEdge(cxn) && !used.has(cxn))];
}
