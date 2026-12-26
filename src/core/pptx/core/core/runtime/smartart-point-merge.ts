/** Merging the nodes of an edited diagram into the points its data part already has. */
import type { XmlObject } from '../../types';
import type {
	PptxSmartArtNode,
	PptxSmartArtTextParagraph,
	PptxSmartArtTextRun,
} from '../../types/smart-art';
import { MAX_SMARTART_NODES } from '../builders/smart-art-text-helpers';
import { applySmartArtPointAttributes } from '../../utils/smartart-data-model-attributes';
import {
	applySmartArtNodeStyleToPoint,
	clearSmartArtPointFormatting,
	clearSmartArtPointTransform,
} from './smartart-style-xml';
import { buildSmartArtTextParagraph } from './smartart-text-paragraphs';
import { reconcileSmartArtTextParagraphs } from './smartart-text-reconciliation';
import {
	NON_CONTENT_POINT_TYPES,
	buildMultiRunParagraph,
	buildPointFromParagraphs,
	buildPointFromRuns,
	buildPointText,
	isContentPoint,
	pointType,
	shouldRebuildFromParagraphs,
	shouldRebuildFromRuns,
} from './smartart-xml-builders';

/** Read the `@_modelId` of a parsed `dgm:pt`, normalised to a trimmed string. */
function pointModelId(pt: XmlObject): string {
	return String(pt['@_modelId'] || '').trim();
}

/**
 * Rebuild the first paragraph of an EXISTING `dgm:t` body from preserved runs
 * while keeping the surrounding `a:bodyPr` / `a:lstStyle` keys that already
 * exist on the point.
 */
function applyRunsToExistingBody(pt: XmlObject, tKey: string, runs: PptxSmartArtTextRun[]): void {
	const body = pt[tKey];
	if (!body || typeof body !== 'object' || Array.isArray(body)) {
		pt[tKey] = buildPointFromRuns(runs);
		return;
	}
	const bodyObj = body as XmlObject;
	const pKey = Object.keys(bodyObj).find((k) => stripPrefix(k) === 'p');
	bodyObj[pKey ?? 'a:p'] = buildMultiRunParagraph(runs);
}

function applyParagraphsToExistingBody(
	pt: XmlObject,
	tKey: string,
	paragraphs: PptxSmartArtTextParagraph[],
): void {
	const body = pt[tKey];
	if (!body || typeof body !== 'object' || Array.isArray(body)) {
		pt[tKey] = buildPointFromParagraphs(paragraphs);
		return;
	}
	const bodyObj = body as XmlObject;
	const pKey = Object.keys(bodyObj).find((key) => stripPrefix(key) === 'p') ?? 'a:p';
	const built = paragraphs.map(buildSmartArtTextParagraph);
	bodyObj[pKey] = built.length === 1 ? built[0] : built;
}

/**
 * Replace the run text of an EXISTING point's `dgm:t` in place while keeping
 * the rest of the point (prSet, spPr, extLst, run properties, etc.) intact.
 *
 * When the node carries preserved per-run formatting whose joined text still
 * matches the current node text, the paragraph is rebuilt from those runs so
 * per-run rich text is not flattened to a single run. Otherwise the existing
 * single-run text is updated in place.
 *
 * When the point has no recognisable run, the whole `dgm:t` is rebuilt; that
 * only happens for points that never carried editable text, so nothing of
 * value is lost.
 */
function applyTextToExistingPoint(pt: XmlObject, node: PptxSmartArtNode): void {
	const text = node.text;
	const rebuildFromParagraphs = shouldRebuildFromParagraphs(node);
	const rebuildFromRuns = shouldRebuildFromRuns(node);
	const tKey = Object.keys(pt).find((k) => stripPrefix(k) === 't');
	if (!tKey) {
		pt['dgm:t'] = rebuildFromParagraphs
			? buildPointFromParagraphs(node.paragraphs, node.text)
			: rebuildFromRuns
				? buildPointFromRuns(node.runs)
				: buildPointText(text);
		return;
	}

	if (rebuildFromParagraphs) {
		applyParagraphsToExistingBody(
			pt,
			tKey,
			reconcileSmartArtTextParagraphs(node.paragraphs, node.text),
		);
		return;
	}

	if (rebuildFromRuns) {
		applyRunsToExistingBody(pt, tKey, node.runs);
		return;
	}

	const body = pt[tKey];
	if (!body || typeof body !== 'object' || Array.isArray(body)) {
		pt[tKey] = buildPointText(text);
		return;
	}

	const bodyObj = body as XmlObject;
	const pKey = Object.keys(bodyObj).find((k) => stripPrefix(k) === 'p');
	const paragraph = pKey ? bodyObj[pKey] : undefined;
	if (node.paragraphs?.length) {
		bodyObj[pKey ?? 'a:p'] = buildPointText(text)['a:p'];
		return;
	}
	// Multiple paragraphs / runs are uncommon for SmartArt content points; the
	// simplest faithful behaviour is to rewrite the single-run body, preserving
	// the surrounding bodyPr / lstStyle keys that already exist on the point.
	if (!pKey || Array.isArray(paragraph) || !paragraph || typeof paragraph !== 'object') {
		bodyObj[pKey ?? 'a:p'] = {
			'a:r': {
				'a:rPr': { '@_lang': 'en-US', '@_dirty': '0' },
				'a:t': text,
			},
		};
		return;
	}

	const paragraphObj = paragraph as XmlObject;
	const rKey = Object.keys(paragraphObj).find((k) => stripPrefix(k) === 'r');
	const run = rKey ? paragraphObj[rKey] : undefined;
	if (!rKey || Array.isArray(run) || !run || typeof run !== 'object') {
		paragraphObj[rKey ?? 'a:r'] = {
			'a:rPr': { '@_lang': 'en-US', '@_dirty': '0' },
			'a:t': text,
		};
		return;
	}

	const runObj = run as XmlObject;
	const textKey = Object.keys(runObj).find((k) => stripPrefix(k) === 't');
	runObj[textKey ?? 'a:t'] = text;
}

/** Strip the namespace prefix from an XML key (e.g. `dgm:t` -> `t`). */
function stripPrefix(key: string): string {
	const idx = key.indexOf(':');
	return idx >= 0 ? key.slice(idx + 1) : key;
}

/**
 * The content points the reader left out of the model, which holds the first
 * {@link MAX_SMARTART_NODES}. Not being in the model does not make them deleted.
 */
export function unreadSmartArtNodeIds(points: readonly XmlObject[]): Set<string> {
	const ids = points.filter((point) => point && isContentPoint(point)).map(pointModelId);
	return new Set(ids.filter(Boolean).slice(MAX_SMARTART_NODES));
}

/**
 * Surgically merge in-memory content nodes into the EXISTING parsed point
 * list, preserving every non-content point (doc / pres / parTrans / sibTrans)
 * and every point's `prSet` / `spPr` / `extLst` untouched.
 *
 * Rules:
 *  - Update the text of existing content points matched by `@_modelId`.
 *  - Append newly-added content points (those whose id is not already present),
 *    preserving their `nodeType` when set.
 *  - Drop content points whose `@_modelId` is no longer in `nodes`, unless `unread` names them.
 *  - Leave all non-content points exactly where they are, in order.
 *
 * @param existingPts Parsed `dgm:pt` objects from the loaded data model.
 * @param nodes Current in-memory content nodes.
 * @returns A new ordered array of `dgm:pt` objects for the saved data model.
 */
export function mergeSmartArtPointXml(
	existingPts: XmlObject[],
	nodes: PptxSmartArtNode[],
	clearDirectFormatting = false,
	unread?: ReadonlySet<string>,
): XmlObject[] {
	// Points can share an id. They are in the order of `nodes` then, so each takes its own.
	const desiredById = new Map<string, PptxSmartArtNode[]>();
	for (const node of nodes) {
		const id = String(node.id || '').trim();
		if (id.length > 0) {
			const sharing = desiredById.get(id);
			if (sharing) sharing.push(node);
			else desiredById.set(id, [node]);
		}
	}

	const seenContentIds = new Set<string>();
	const merged: XmlObject[] = [];

	for (const pt of existingPts) {
		if (!pt || typeof pt !== 'object') {
			continue;
		}
		if (!isContentPoint(pt)) {
			if (clearDirectFormatting && pointType(pt) === 'pres') clearSmartArtPointTransform(pt);
			merged.push(pt);
			continue;
		}

		const modelId = pointModelId(pt);
		const sharing = modelId.length > 0 ? desiredById.get(modelId) : undefined;
		const desired = sharing && sharing.length > 1 ? sharing.shift() : sharing?.[0];
		if (!desired) {
			// Content point whose model id was deleted: drop it. One the model never had stays.
			if (unread?.has(modelId)) merged.push(pt);
			continue;
		}

		// Update the text in place, keeping prSet / spPr / extLst intact and
		// preserving per-run formatting when the node was not text-edited.
		applyTextToExistingPoint(pt, desired);
		applySmartArtPointAttributes(pt, desired);
		if (clearDirectFormatting) clearSmartArtPointFormatting(pt);
		// Write any per-node colour / emphasis override so it round-trips.
		applySmartArtNodeStyleToPoint(pt, desired.style);
		seenContentIds.add(modelId);
		merged.push(pt);
	}

	// Append newly-added content points that had no existing counterpart.
	for (const node of nodes) {
		const id = String(node.id || '').trim();
		if (id.length === 0 || seenContentIds.has(id)) {
			continue;
		}
		const ptNode: XmlObject = { '@_modelId': id };
		if (node.nodeType && !NON_CONTENT_POINT_TYPES.has(node.nodeType)) {
			ptNode['@_type'] = node.nodeType;
		}
		applySmartArtPointAttributes(ptNode, node);
		ptNode['dgm:t'] = shouldRebuildFromParagraphs(node)
			? buildPointFromParagraphs(node.paragraphs, node.text)
			: shouldRebuildFromRuns(node)
				? buildPointFromRuns(node.runs)
				: buildPointText(node.text);
		applySmartArtNodeStyleToPoint(ptNode, node.style);
		merged.push(ptNode);
	}

	return merged;
}
