// Find the pictures and charts a save stops using. Deleting a drawing can otherwise leave its
// image or embedded spreadsheet in the file, where whoever gets it can still read it.
import type JSZip from 'jszip';
import { partNameKey, relationshipSource, resolvePartPath } from '../opc/index';
import type { DocxChart } from './chart-model';
import { deepEqual } from './deep-equal';
import { documentBlockLists } from './document-paragraphs';
import type { InlineImage } from './inline-model';
import type { Block, DocumentModel } from './model';
import { chartReferences, isChartLink, pruneReleasedCharts } from './prune-charts';
import { readRelationships } from './prune-media';
import { describeRelationship } from './relationship-allocator';
import type { ShapeSpec } from './shape-model';

/** A story can release its own relationship even when another story keeps the same image. */
class DrawingCounts extends Map<string, number> {
	add(key: string): void {
		this.set(key, (this.get(key) ?? 0) + 1);
	}
}

function addChart({ id, relId, partName }: DocxChart, found: DrawingCounts): void {
	found.add(`chart ${id} ${relId} ${partName}`);
}

/** Adds what the fills of a shape and the members of a group show to `found`. */
function addShape({ fill, line, groupChildren }: ShapeSpec, found: DrawingCounts): void {
	for (const paint of [fill, line?.fill])
		if (paint?.kind === 'picture') found.add(`fill ${paint.relId ?? paint.linkRelId}`);
	for (const { shape, picture, chart, textBoxContent } of groupChildren ?? []) {
		if (chart) addChart(chart, found);
		if (shape) addShape(shape, found);
		if (picture) found.add(picture.partName);
		if (textBoxContent) addBlocks(textBoxContent.blocks, found);
	}
}

function addImage(image: InlineImage, found: DrawingCounts): void {
	const { partName, svgPartName, pictureFill, linkedPicture, relId, shape } = image;
	const parts = [partName, svgPartName, pictureFill?.layer?.partName, linkedPicture?.url];
	for (const name of parts) if (name) found.add(name);
	// Some drawings only say which relationship they name, and that is local to their story.
	if (!partName && relId) found.add(`${image.drawingName} ${relId}`);
	if (image.chart) addChart(image.chart, found);
	if (shape) addShape(shape, found);
	if (image.textBoxContent) addBlocks(image.textBoxContent.blocks, found);
}

function addBlocks(blocks: readonly Block[], found: DrawingCounts): void {
	for (const block of blocks)
		if (block.type === 'paragraph') {
			for (const { image } of block.runs) if (image) addImage(image, found);
		} else
			for (const row of block.rows)
				for (const cell of row) addBlocks(cell.sourceBlocks ?? cell.paragraphs, found);
}

function shownIn(model: DocumentModel): DrawingCounts {
	const found = new DrawingCounts();
	for (const blocks of documentBlockLists(model)) addBlocks(blocks, found);
	return found;
}

/** Skip the package scan unless a drawing might have been removed. */
function losesDrawing(base: DocumentModel, model: DocumentModel): boolean {
	// Comments keep their pictures as markup.
	if (
		base.comments?.some((comment) => comment.contentRelationships) &&
		!deepEqual(base.comments, model.comments ?? [])
	)
		return true;
	const before = shownIn(base);
	if (!before.size) return false;
	const after = shownIn(model);
	for (const [drawing, count] of before) if ((after.get(drawing) ?? 0) < count) return true;
	return false;
}

/** Every value in quotes that can be a relationship id, in one pass over a part. */
const quoted = (xml: string): Set<string> =>
	new Set(Array.from(xml.matchAll(/["']([\w.-]+)(?=["'])/g), ([, id]) => id!));

/**
 * Consider only relationships that the owner cited in the opened file and no longer cites in
 * its saved XML. A tracked deletion still cites its drawing until the deletion is accepted.
 */
export async function releaseDeletedDrawings(
	zip: JSZip,
	released: Set<string>,
	base: DocumentModel,
	model: DocumentModel,
	original: () => Promise<JSZip>,
): Promise<void> {
	if (!losesDrawing(base, model)) return;
	const source = await original();
	const charts = new Map<string, Map<string, string>>();
	for (const relsName of Object.keys(source.files)) {
		const owner = /\.rels$/i.test(relsName) ? relationshipSource(relsName) : undefined;
		const part = owner && source.file(owner);
		if (!part) continue;
		const drawings = [
			...(readRelationships(await source.file(relsName)?.async('string')) ?? []),
		].filter(([, rel]) => rel.type.endsWith('/image') || isChartLink(rel));
		if (!drawings.length) continue;
		const before = await part.async('string');
		const after = (await zip.file(owner)?.async('string')) ?? '';
		if (before === after) continue;
		const named = quoted(before);
		const kept = quoted(after);
		const hasCharts = drawings.some(([, rel]) => isChartLink(rel));
		const oldCharts = hasCharts && chartReferences(before);
		const newCharts = hasCharts && chartReferences(after);
		for (const [id, relationship] of drawings) {
			if (isChartLink(relationship)) {
				if (!oldCharts || !newCharts || !oldCharts.has(id) || newCharts.has(id)) continue;
				const links = charts.get(relsName) ?? new Map<string, string>();
				links.set(id, partNameKey(resolvePartPath(owner, relationship.target)));
				charts.set(relsName, links);
				continue;
			}
			if (!named.has(id) || kept.has(id)) continue;
			released.add(
				relationship.mode === 'External'
					? describeRelationship(relationship)
					: resolvePartPath(owner, relationship.target).replace(/^\//, ''),
			);
		}
	}
	if (charts.size) await pruneReleasedCharts(zip, charts);
}
