// The drawings that a save can only write as the opened file holds them: legacy VML artwork, SmartArt,
// a group with a picture, a box with a shadow. Each keeps its markup while it stays where it was read.
// One that moved (Enter in front of it, a drag, a paste) has none there, and a drawing made from the
// model alone would be a picture without a file, which Word refuses together with the document.
// `moved-drawings.ts` reads the markup before such a save, the writer of drawings asks for it here.
import type { DocPrIdAllocator } from './docpr-ids';
import type { InlineImage } from './inline-model';
import type { ShapeSpec } from './shape-model';

/** How the opened file wrote a drawing. */
interface SourceDrawing {
	/** The drawing as it was read. */
	image: InlineImage;
	xml: string;
	relationships: NonNullable<InlineImage['sourceRelationships']>;
}

export type FindSourceDrawing = (image: InlineImage) => SourceDrawing | undefined;

/** The drawings that a save moves, by the allocator that all its parts share. */
const moved = new WeakMap<DocPrIdAllocator, FindSourceDrawing>();

export const rememberMoved = (docPrIds: DocPrIdAllocator, find: FindSourceDrawing): void =>
	void moved.set(docPrIds, find);

/** How the opened file wrote `image`, with the drawing as it was read there. */
export const sourceDrawing = (
	docPrIds: DocPrIdAllocator | undefined,
	image: InlineImage,
): SourceDrawing | undefined => docPrIds && moved.get(docPrIds)?.(image);

/** Whether the group writer refuses `shape`, or would make a plain group of a canvas. */
const isKeptGroup = ({ groupChildren, sourceOnly, lockedCanvas }: ShapeSpec): boolean =>
	Boolean(sourceOnly || lockedCanvas) ||
	(groupChildren ?? []).some(({ picture, shape }) => picture || (shape && isKeptGroup(shape)));

/** Whether no writer makes all of `image` anew: the model does not describe it, or not whole. */
export const isKeptDrawing = ({ shape, ...image }: InlineImage): boolean =>
	!image.partName &&
	!image.sourceXml &&
	!image.linkedPicture &&
	!image.chart &&
	!image.ink &&
	!image.textBoxEditable &&
	!image.watermark &&
	!image.pictureWatermark &&
	!image.signatureLine &&
	!image.diagram?.inserted &&
	(shape?.groupChildren
		? image.unsupported === 'Drawing canvas' || isKeptGroup(shape)
		: !shape?.editable && !shape?.textBoxFrame);

/**
 * Whether the file can have a second drawing like the kept drawing `image`: SmartArt has parts, which two
 * drawings cannot share, and one that the model says nothing of could be any of its kind.
 */
export const isRepeatable = (image: InlineImage): boolean =>
	isKeptDrawing(image) && Boolean(image.shape) && !image.diagram;
