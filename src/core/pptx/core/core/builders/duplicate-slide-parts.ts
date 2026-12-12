import type JSZip from 'jszip';
import { clonePartGraph, relativePartTarget } from '../../../../opc/clone-part-graph';
import { resolvePartPath, type Relationship } from '../../../../opc/relationships';
import { cloneSlide } from '../../utils/clone-utils';
import type { PptxSlide } from '../../types';

// These targets belong to the presentation, not to the duplicated slide or element.
const SHARED_RELATIONSHIPS = new Set([
	'slide',
	'slideLayout',
	'slideMaster',
	'notesMaster',
	'handoutMaster',
	'theme',
	'hyperlink',
]);
/**
 * Whether a copy of a slide, or of a part an element owns, gets its own copy of this
 * relationship's target. Presentation-level parts (layouts, masters, other slides) and hyperlinks
 * stay shared; everything else the source part reaches is copied.
 */
export const copiesRelationshipTarget = (relationship: Relationship): boolean =>
	!SHARED_RELATIONSHIPS.has(relationship.type.slice(relationship.type.lastIndexOf('/') + 1));

const RAW_XML_KEYS = new Set(['rawXml', 'rawTiming', 'inkPartRawXml', 'rawMediaReferenceXml']);

/**
 * A chart's embedded workbook target (`externalData.targetPath`) is relative to the chart part, so
 * a copied chart points at its own copy of the workbook rather than writing into the source's.
 */
function remapChartWorkbookTarget(
	value: Record<string, unknown>,
	copies: ReadonlyMap<string, string>,
): void {
	const chartPart = value.chartPartPath;
	const external = value.externalData as { targetPath?: unknown; isExternal?: unknown } | undefined;
	if (typeof chartPart !== 'string' || typeof external?.targetPath !== 'string') return;
	if (external.isExternal) return;
	const copiedChart = copies.get(chartPart);
	const copiedWorkbook = copies.get(resolvePartPath(chartPart, external.targetPath));
	if (copiedChart && copiedWorkbook)
		value.externalData = {
			...external,
			targetPath: relativePartTarget(copiedChart, copiedWorkbook),
		};
}

/** Remap typed package paths without changing text, URLs or XML relationship IDs. */
export function remapPartPaths(
	value: unknown,
	copies: ReadonlyMap<string, string>,
	seen = new WeakSet<object>(),
): void {
	if (
		!copies.size ||
		!value ||
		typeof value !== 'object' ||
		seen.has(value) ||
		ArrayBuffer.isView(value)
	)
		return;
	seen.add(value);
	remapChartWorkbookTarget(value as Record<string, unknown>, copies);
	for (const [key, child] of Object.entries(value)) {
		if (RAW_XML_KEYS.has(key)) continue;
		if (typeof child === 'string' && /path$/iu.test(key)) {
			const destination = copies.get(child);
			if (destination) (value as Record<string, unknown>)[key] = destination;
		} else {
			remapPartPaths(child, copies, seen);
		}
	}
}

/** Copy owned parts, including chart dependencies and notes with their slide backlink. */
export async function duplicateSlideParts(
	zip: JSZip,
	slide: PptxSlide,
	sourcePart: string,
): Promise<Map<string, string>> {
	const copies = await clonePartGraph({
		zip,
		sourcePart,
		targetPart: slide.id,
		shouldClone: copiesRelationshipTarget,
	});
	// Some editor callers used shallow copies. Detach the model before changing
	// paths so a clone's save cannot redirect its source chart to the copied part.
	Object.assign(slide, cloneSlide(slide));
	remapPartPaths(slide, copies);
	return copies;
}
