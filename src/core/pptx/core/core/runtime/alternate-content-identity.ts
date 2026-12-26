import type { XmlObject } from '../../types';
import { SHAPE_TREE_ELEMENT_TAGS, type AlternateContentBlock } from '../../utils';
import { findCnvPrNode } from '../../utils/shape-ids';

const AC_SCAN_TAGS: readonly string[] = [
	...SHAPE_TREE_ELEMENT_TAGS,
	'p16:model3D',
	'pslz:sldZm',
	'psezm:sectionZm',
	'psuz:summaryZm',
];

function asObjects(value: unknown): XmlObject[] {
	if (Array.isArray(value)) {
		return value.filter(
			(item): item is XmlObject =>
				typeof item === 'object' && item !== null && !Array.isArray(item),
		);
	}
	return typeof value === 'object' && value !== null ? [value as XmlObject] : [];
}

function shapeIdentityKey(tag: string, node: XmlObject): string | undefined {
	const rawId = findCnvPrNode(node)?.['@_id'];
	if (rawId === undefined) return undefined;
	const id = String(rawId).trim();
	return id.length > 0 ? `${tag}\0${id}` : undefined;
}

function recordNode(
	tag: string,
	node: XmlObject,
	blocksByRawXml: WeakMap<XmlObject, AlternateContentBlock>,
	byIdentity: Map<string, AlternateContentBlock | undefined>,
): void {
	const block = blocksByRawXml.get(node);
	if (!block) return;
	const key = shapeIdentityKey(tag, node);
	if (!key) return;
	if (!byIdentity.has(key)) {
		byIdentity.set(key, block);
	} else if (byIdentity.get(key) !== block) {
		byIdentity.set(key, undefined);
	}
}

/**
 * Snapshot the slide's existing `mc:AlternateContent` envelopes keyed by `(tag, cNvPr/@id)`.
 *
 * In a shared collaboration session, `element.rawXml` arrives deserialized from Yjs JSON, so its
 * object identity no longer matches the parsed `XmlObject` recorded in `alternateContentBlocks`.
 * Snapshotting the slide's cached `spTree` before the save overwrites it lets
 * `reapplyAlternateContentEnvelopes` recover the original envelope (with its `mc:Fallback` branch)
 * when the shape's `(tag, id)` is unambiguous on this slide.
 */
export function collectAlternateContentByIdentity(
	spTree: XmlObject,
	blocksByRawXml: WeakMap<XmlObject, AlternateContentBlock>,
): Map<string, AlternateContentBlock | undefined> {
	const byIdentity = new Map<string, AlternateContentBlock | undefined>();
	for (const tag of AC_SCAN_TAGS) {
		for (const node of asObjects(spTree[tag])) {
			recordNode(tag, node, blocksByRawXml, byIdentity);
		}
	}
	for (const ac of asObjects(spTree['mc:AlternateContent'])) {
		for (const branchKey of ['mc:Choice', 'mc:Fallback'] as const) {
			for (const branch of asObjects(ac[branchKey])) {
				for (const tag of AC_SCAN_TAGS) {
					for (const node of asObjects(branch[tag])) {
						recordNode(tag, node, blocksByRawXml, byIdentity);
					}
				}
			}
		}
	}
	return byIdentity;
}

/**
 * Look up the `mc:AlternateContent` envelope for a live shape-tree node, falling back to the
 * slide's `(tag, cNvPr/@id)` snapshot when the node was cloned across a collaboration boundary.
 * When recovered, the live node is registered in `blocksByRawXml` so downstream envelope checks
 * and subsequent saves find it directly.
 */
export function resolveAlternateContentBlock(
	tag: string,
	node: XmlObject,
	blocksByRawXml: WeakMap<XmlObject, AlternateContentBlock>,
	byIdentity?: ReadonlyMap<string, AlternateContentBlock | undefined>,
): AlternateContentBlock | undefined {
	const direct = blocksByRawXml.get(node);
	if (direct) return direct;
	if (!byIdentity || byIdentity.size === 0) return undefined;
	const key = shapeIdentityKey(tag, node);
	if (!key) return undefined;
	const recovered = byIdentity.get(key);
	if (recovered) {
		blocksByRawXml.set(node, recovered);
	}
	return recovered;
}
