/**
 * An element without its parts: the same thing, made again from what the model holds of it, the way
 * an element drawn in the editor is saved. Used when a part cannot come along to another file.
 *
 * @module core/carried/plain-element
 */
import type { PicturePptxElement, PptxElement } from '../types';

type Fields = Record<string, unknown>;

/** `value` without `keys`. */
function without<T extends object>(value: T, keys: readonly string[]): T {
	const copy = { ...value } as Fields;
	for (const key of keys) delete copy[key];
	return copy as T;
}

const isInline = (url: unknown): url is string =>
	typeof url === 'string' && /^data:[^,]+;base64,/iu.test(url);

function pictureOf(element: PptxElement, urls: readonly unknown[]): PptxElement | undefined {
	const imageData = urls.find((url) => isInline(url) && url.startsWith('data:image/'));
	if (typeof imageData !== 'string') return undefined;
	const { id, name, x, y, width, height, rotation, flipHorizontal, flipVertical, hidden } = element;
	const altText = 'altText' in element ? element.altText : undefined;
	const picture: PicturePptxElement = {
		type: 'picture',
		id,
		x,
		y,
		width,
		height,
		imageData,
		...(name !== undefined && { name }),
		...(rotation !== undefined && { rotation }),
		...(flipHorizontal !== undefined && { flipHorizontal }),
		...(flipVertical !== undefined && { flipVertical }),
		...(hidden !== undefined && { hidden }),
		...(altText !== undefined && { altText }),
	};
	return picture;
}

const PICTURE_PARTS = ['imagePath', 'svgPath', 'svgData', 'originalPicturePath'];
const CHART_PARTS = [
	'chartPartPath',
	'chartRelationshipId',
	'colorStylePartPath',
	'externalData',
	'structureEdits',
	'savedRevision',
];
const DIAGRAM_PARTS = ['dataRelId', 'layoutRelId', 'styleRelId', 'colorsRelId', 'drawingRelId'];

/** `undefined` when the model holds nothing that could be shown. */
export function plainElement(element: PptxElement): PptxElement | undefined {
	switch (element.type) {
		case 'picture':
		case 'image':
			// The markup stays: the save gives the picture in it the new part.
			return isInline(element.imageData)
				? { ...without(element, PICTURE_PARTS), imageDataEdited: true }
				: undefined;
		case 'chart':
			return element.chartData
				? {
						...without(element, ['rawXml', 'extensionXml']),
						chartData: without(element.chartData, CHART_PARTS),
					}
				: undefined;
		case 'smartArt':
			return element.smartArtData
				? {
						...without(element, ['rawXml', 'extensionXml']),
						smartArtData: without(element.smartArtData, DIAGRAM_PARTS),
					}
				: undefined;
		case 'ole':
			return !element.isLinked && isInline(element.oleEmbeddedData)
				? without(element, ['rawXml', 'extensionXml', 'oleTarget', 'previewImagePath'])
				: pictureOf(element, [element.previewImageData, element.previewImage]);
		case 'media':
			return isInline(element.mediaData)
				? without(element, [
						'rawXml',
						'rawMediaReferenceXml',
						'mediaPath',
						'embeddedMediaPath',
						'posterFramePath',
						'isLinked',
					])
				: pictureOf(element, [element.posterFrameData]);
		case 'model3d':
			return isInline(element.modelData)
				? without(element, ['rawXml', 'extensionXml', 'modelPath', 'imagePath'])
				: pictureOf(element, [element.imageData, element.posterImage]);
		case 'zoom':
			return pictureOf(element, [
				element.imageData,
				...(element.summaryTargets ?? []).map((target) => target.imageData),
			]);
		case 'contentPart':
			return element.inkStrokes?.length
				? without(element, ['rawXml', 'inkPartPath', 'inkPartRawXml'])
				: undefined;
		case 'ink':
			return element.inkPaths?.length ? without(element, ['rawXml', 'extensionXml']) : undefined;
		case 'unknown':
			return undefined;
		default:
			return element;
	}
}
