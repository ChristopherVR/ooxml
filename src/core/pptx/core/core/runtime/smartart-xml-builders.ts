import { createOfficeGuid } from '../../../../crypto/uuid';
import { randomIdSource, type IdSource } from '../../../../opc/reproducible';
import type { XmlObject } from '../../types';
import type {
	PptxSmartArtNode,
	PptxSmartArtConnection,
	PptxSmartArtTextParagraph,
	PptxSmartArtTextRun,
} from '../../types/smart-art';
import {
	applySmartArtConnectionAttributes,
	applySmartArtPointAttributes,
} from '../../utils/smartart-data-model-attributes';
import { buildSmartArtTextParagraph, smartArtParagraphsText } from './smartart-text-paragraphs';
import { reconcileSmartArtTextParagraphs } from './smartart-text-reconciliation';

/**
 * Point `@_type` values that are NOT user-editable content nodes.
 *
 * Per ECMA-376 (DrawingML diagrams) the data model carries structural and
 * presentation points alongside the content points the user types into:
 *   - `doc`      the root document point
 *   - `pres`     presentation points produced by the layout engine
 *   - `parTrans` / `sibTrans` parent / sibling transition points
 *
 * These MUST be preserved verbatim on round-trip: PowerPoint relies on them
 * (and on each point's `prSet` / `spPr` / `extLst`) to re-render the diagram.
 * Content points are everything else (no `@_type`, or `type="node"`/`"asst"`).
 */
export const NON_CONTENT_POINT_TYPES: ReadonlySet<string> = new Set([
	'doc',
	'pres',
	'parTrans',
	'sibTrans',
]);

/** Read the `@_type` of a parsed `dgm:pt`, normalised to a trimmed string. */
export function pointType(pt: XmlObject): string {
	return String(pt['@_type'] || '').trim();
}

/** True when a parsed `dgm:pt` is a user-editable content point. */
export function isContentPoint(pt: XmlObject): boolean {
	return !NON_CONTENT_POINT_TYPES.has(pointType(pt));
}

/**
 * Build the `dgm:t` text body for a SmartArt content point.
 */
export function buildPointText(text: string): XmlObject {
	return {
		'a:bodyPr': {},
		'a:lstStyle': {},
		'a:p': {
			'a:r': {
				'a:rPr': { '@_lang': 'en-US', '@_dirty': '0' },
				'a:t': text,
			},
		},
	};
}

/** Join the text of an in-memory run list. */
function joinRunText(runs: PptxSmartArtTextRun[] | undefined): string {
	return (runs ?? []).map((run) => run.text).join('');
}

/**
 * Build a multi-run `a:p` body from preserved per-run text + properties,
 * keeping each run's `a:rPr` verbatim so per-run formatting survives.
 */
export function buildMultiRunParagraph(runs: PptxSmartArtTextRun[]): XmlObject {
	const runObjects: XmlObject[] = runs.map((run) => {
		const rObj: XmlObject = {};
		rObj['a:rPr'] = (run.rPr as XmlObject | undefined) ?? { '@_lang': 'en-US', '@_dirty': '0' };
		rObj['a:t'] = run.text;
		return rObj;
	});
	return { 'a:r': runObjects.length === 1 ? runObjects[0] : runObjects };
}

/**
 * Decide whether the node's preserved per-run formatting should be rebuilt.
 *
 * Runs are only honoured when there is genuine per-run structure to preserve
 * (more than one run, or a single run carrying its own `a:rPr`) AND the joined
 * run text still equals the node's current text. When the user edits the node,
 * `node.text` diverges from the joined run text, so we fall back to the
 * single-run path and do not resurrect stale runs.
 */
export function shouldRebuildFromRuns(node: PptxSmartArtNode): node is PptxSmartArtNode & {
	runs: PptxSmartArtTextRun[];
} {
	const runs = node.runs;
	if (!runs || runs.length === 0) {
		return false;
	}
	const hasRichRun = runs.length > 1 || Boolean(runs[0]?.rPr);
	if (!hasRichRun) {
		return false;
	}
	return joinRunText(runs) === node.text;
}

/** True when the complete typed paragraph model still represents node text. */
export function shouldRebuildFromParagraphs(
	node: PptxSmartArtNode,
): node is PptxSmartArtNode & { paragraphs: PptxSmartArtTextParagraph[] } {
	return Boolean(node.paragraphs?.length);
}

/**
 * Build a `dgm:t` text body from preserved per-run text + properties.
 */
export function buildPointFromRuns(runs: PptxSmartArtTextRun[]): XmlObject {
	return {
		'a:bodyPr': {},
		'a:lstStyle': {},
		'a:p': buildMultiRunParagraph(runs),
	};
}

/** Build a complete `dgm:t` body from typed SmartArt paragraphs. */
export function buildPointFromParagraphs(
	paragraphs: PptxSmartArtTextParagraph[],
	desiredText = smartArtParagraphsText(paragraphs),
): XmlObject {
	const built = reconcileSmartArtTextParagraphs(paragraphs, desiredText).map(
		buildSmartArtTextParagraph,
	);
	return {
		'a:bodyPr': {},
		'a:lstStyle': {},
		'a:p': built.length === 1 ? built[0] : built,
	};
}

/**
 * Build XML point-node objects (`dgm:pt`) from in-memory SmartArt nodes.
 *
 * NOTE: this produces content points only and is NOT used for the round-trip
 * save path (which uses `mergeSmartArtPointXml` to preserve presentation
 * and structural points). It remains for callers that synthesise a brand-new
 * point list from scratch.
 */
export function buildSmartArtPointXml(nodes: PptxSmartArtNode[]): XmlObject[] {
	return nodes.map((node) => {
		const ptNode: XmlObject = {
			'@_modelId': node.id,
		};
		if (node.nodeType) {
			ptNode['@_type'] = node.nodeType;
		}
		applySmartArtPointAttributes(ptNode, node);
		ptNode['dgm:t'] = shouldRebuildFromParagraphs(node)
			? buildPointFromParagraphs(node.paragraphs, node.text)
			: shouldRebuildFromRuns(node)
				? buildPointFromRuns(node.runs)
				: buildPointText(node.text);
		return ptNode;
	});
}

/**
 * Generate a `{GUID}`-formatted id matching the format PowerPoint uses for
 * `dgm:pt`/`dgm:cxn` `@_modelId` values. Every `dgm:cxn` requires a unique
 * `@_modelId`, just like `dgm:pt` does.
 */
export function newSmartArtGuid(ids: IdSource = randomIdSource): string {
	return createOfficeGuid(ids);
}

/**
 * Build XML connection-node objects (`dgm:cxn`) from in-memory connections.
 *
 * NOT used for the round-trip save path (which uses
 * {@link mergeSmartArtConnectionXml} to preserve each existing connection's
 * `modelId` / `parTransId` / `sibTransId` / `presId`). It remains for callers
 * that synthesise a brand-new connection list from scratch.
 */
export function buildSmartArtConnectionXml(connections: PptxSmartArtConnection[]): XmlObject[] {
	return connections.map((conn) => {
		const cxnNode: XmlObject = {};
		applySmartArtConnectionAttributes(cxnNode, conn, newSmartArtGuid);
		if (conn.type) {
			cxnNode['@_type'] = conn.type;
		}
		if (conn.srcOrd !== undefined) {
			cxnNode['@_srcOrd'] = String(conn.srcOrd);
		}
		if (conn.destOrd !== undefined) {
			cxnNode['@_destOrd'] = String(conn.destOrd);
		}
		return cxnNode;
	});
}
