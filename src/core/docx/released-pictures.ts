// The pictures that a save stops using: one that was deleted with its run, its drawing or its
// header. Their images would stay in the file, where whoever gets it can still read them. This
// only names them: `prune-media.ts` drops a part once nothing in the package refers to it.
import type JSZip from 'jszip';
import { relationshipSource, resolvePartPath } from '../opc/index';
import { deepEqual } from './deep-equal';
import { documentBlockLists } from './document-paragraphs';
import type { InlineImage } from './inline-model';
import type { Block, DocumentModel } from './model';
import { readRelationships } from './prune-media';
import { describeRelationship } from './relationship-allocator';
import type { ShapeSpec } from './shape-model';

/** Adds what the fills of a shape and the members of a group show to `found`. */
function addShape({ fill, line, groupChildren }: ShapeSpec, found: Set<string>): void {
	for (const paint of [fill, line?.fill])
		if (paint?.kind === 'picture') found.add(`fill ${paint.relId ?? paint.linkRelId}`);
	for (const { shape, picture, textBoxContent } of groupChildren ?? []) {
		if (shape) addShape(shape, found);
		if (picture) found.add(picture.partName);
		if (textBoxContent) addBlocks(textBoxContent.blocks, found);
	}
}

function addImage(image: InlineImage, found: Set<string>): void {
	const { partName, svgPartName, pictureFill, linkedPicture, relId, shape } = image;
	const parts = [partName, svgPartName, pictureFill?.layer?.partName, linkedPicture?.url];
	for (const name of parts) if (name) found.add(name);
	// Some drawings only say which relationship they name, and that is local to their story.
	if (!partName && relId) found.add(`${image.drawingName} ${relId}`);
	if (shape) addShape(shape, found);
	if (image.textBoxContent) addBlocks(image.textBoxContent.blocks, found);
}

function addBlocks(blocks: readonly Block[], found: Set<string>): void {
	for (const block of blocks)
		if (block.type === 'paragraph') {
			for (const { image } of block.runs) if (image) addImage(image, found);
		} else
			for (const row of block.rows)
				for (const cell of row) addBlocks(cell.sourceBlocks ?? cell.paragraphs, found);
}

function shownIn(model: DocumentModel): Set<string> {
	const found = new Set<string>();
	for (const blocks of documentBlockLists(model)) addBlocks(blocks, found);
	return found;
}

/** Whether `model` no longer shows a picture that `base` does, or may not. */
function losesPicture(base: DocumentModel, model: DocumentModel): boolean {
	// Comments keep their pictures as markup.
	if (
		base.comments?.some((comment) => comment.contentRelationships) &&
		!deepEqual(base.comments, model.comments ?? [])
	)
		return true;
	const before = shownIn(base);
	if (!before.size) return false;
	const after = shownIn(model);
	return [...before].some((picture) => !after.has(picture));
}

/** Every value in quotes that can be a relationship id, in one pass over a part. */
const quoted = (xml: string): Set<string> =>
	new Set(Array.from(xml.matchAll(/["']([\w.-]+)(?=["'])/g), ([, id]) => id!));

/**
 * Adds to `released` each image that a part of `original` named and the same part of `zip`, as it
 * is saved now, does not. An image that nothing named in the opened file is left alone.
 */
export async function releaseDeletedPictures(
	zip: JSZip,
	released: Set<string>,
	base: DocumentModel,
	model: DocumentModel,
	original: () => Promise<JSZip>,
): Promise<void> {
	if (!losesPicture(base, model)) return;
	const source = await original();
	for (const relsName of Object.keys(source.files)) {
		const owner = /\.rels$/i.test(relsName) ? relationshipSource(relsName) : undefined;
		const part = owner && source.file(owner);
		if (!part) continue;
		const images = [
			...(readRelationships(await source.file(relsName)?.async('string')) ?? []),
		].filter(([, { type }]) => type.endsWith('/image'));
		if (!images.length) continue;
		const before = await part.async('string');
		const after = (await zip.file(owner)?.async('string')) ?? '';
		if (before === after) continue;
		const named = quoted(before);
		const kept = quoted(after);
		for (const [id, relationship] of images) {
			if (!named.has(id) || kept.has(id)) continue;
			released.add(
				relationship.mode === 'External'
					? describeRelationship(relationship)
					: resolvePartPath(owner, relationship.target).replace(/^\//, ''),
			);
		}
	}
}
