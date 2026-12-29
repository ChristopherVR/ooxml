/**
 * missing-pictures.ts: saving while a picture of a shared session has not arrived.
 *
 * Somebody who joins without the file knows each picture by its part, but holds the bytes only
 * once the others have sent them. Such a save keeps everything else: a blank picture stands in
 * for the missing part in the saved file, and the save warns which picture it is. The stand-in
 * is taken out of the package again, so a later save uses the real picture once it is here.
 * Outside a shared session a missing part is still an error: it would be a broken copy or merge.
 * So is it in the write-back over the shared file, which must not replace a picture with a blank.
 */
import type JSZip from 'jszip';
import type { PptxElement, PptxSlide } from '../../types';
import type { CompatibilityWarningInput } from '../../services/PptxCompatibilityService';

export const SAVE_PICTURE_MISSING = 'SAVE_PICTURE_MISSING';

const PNG =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR42mNkAAIAAAoAAv/lxKUAAAAASUVORK5CYII=';
const GIF = 'R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw==';
const SVG = '<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"/>';

interface StandIns {
	shared: boolean;
	replaces: boolean;
	readonly paths: Set<string>;
	/** Taken out again: a part now at such a path is the real picture. */
	removed?: boolean;
	/** Parts an earlier save of this package stood in for. */
	readonly earlier: ReadonlySet<string>;
}

const saves = new WeakMap<JSZip, StandIns>();

/** A save begins: takes out what an earlier, failed one may have left. */
export function beginStandInPictures(zip: JSZip, shared: boolean, replaces: boolean): void {
	removeStandInPictures(zip);
	const last = saves.get(zip);
	saves.set(zip, {
		shared,
		replaces,
		paths: new Set(),
		earlier: new Set([...(last?.earlier ?? []), ...(last?.paths ?? [])]),
	});
}

/**
 * Put a blank picture at the missing `path` of `element` when its bytes are still on their way:
 * the save is of a shared session, or the element holds the room's token for them.
 */
export function standInForMissingPicture(zip: JSZip, element: PptxElement, path: string): boolean {
	const save = saves.get(zip);
	const pending =
		'imageData' in element &&
		typeof element.imageData === 'string' &&
		element.imageData.startsWith('ooxml-media:');
	if (!save || save.replaces || (!save.shared && !pending)) return false;
	save.paths.add(path);
	if (/\.svg$/iu.test(path)) zip.file(path, SVG);
	else zip.file(path, /\.gif$/iu.test(path) ? GIF : PNG, { base64: true });
	return true;
}

type Visit = (element: PptxElement, paths: string[], slide: PptxSlide, number: number) => void;

function visitPictures(slides: readonly PptxSlide[], visit: Visit): void {
	const walk = (elements: readonly PptxElement[], slide: PptxSlide, number: number): void => {
		for (const element of elements) {
			if (element.type === 'group') walk(element.children, slide, number);
			const parts = element as { imagePath?: string; svgPath?: string; posterFramePath?: string };
			const paths = [parts.imagePath, parts.svgPath, parts.posterFramePath];
			visit(
				element,
				paths.filter((path) => path !== undefined),
				slide,
				number,
			);
		}
	};
	slides.forEach((slide, index) => walk(slide.elements, slide, index + 1));
}

/**
 * Stand in again for a part an earlier save stood in for and that still has not arrived: that save
 * already pointed the picture's relationship at it, so binding no longer asks for the part.
 */
export function standInForMissingPictures(zip: JSZip, slides: readonly PptxSlide[]): void {
	const earlier = saves.get(zip)?.earlier;
	if (!earlier?.size) return;
	visitPictures(slides, (element, paths) => {
		for (const path of paths) {
			if (!earlier.has(path) || zip.file(path)) continue;
			// The bytes have arrived since: they are written as a new part.
			if ('imageData' in element && element.imageData?.startsWith('data:image/')) {
				element.imageDataEdited = true;
			} else standInForMissingPicture(zip, element, path);
		}
	});
}

/** One warning for each picture of `slides` that a stand-in was written for. */
export function standInPictureWarnings(
	zip: JSZip,
	slides: readonly PptxSlide[],
): CompatibilityWarningInput[] {
	const missing = saves.get(zip)?.paths;
	if (!missing?.size) return [];
	const warnings: CompatibilityWarningInput[] = [];
	visitPictures(slides, (element, paths, slide, number) => {
		const path = paths.find((part) => missing.has(part));
		if (path === undefined) return;
		warnings.push({
			code: SAVE_PICTURE_MISSING,
			message: `Picture '${element.name || element.id}' on slide ${number} has not arrived ('${path}'): the saved file holds a blank picture in its place.`,
			severity: 'warning',
			scope: 'save',
			slideId: slide.id,
			elementId: element.id,
			place: { slide: number, name: element.name || path.slice(path.lastIndexOf('/') + 1) },
		});
	});
	return warnings;
}

export function removeStandInPictures(zip: JSZip): void {
	const save = saves.get(zip);
	if (!save || save.removed) return;
	for (const path of save.paths) zip.remove(path);
	save.removed = true;
}
