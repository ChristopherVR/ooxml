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
	/** Whether the drawing is still where it was read, so that another like it is a second one. */
	inPlace?: boolean;
}

/** A part that a drawing brings into a package, and the parts that one names in turn. */
export interface CarriedPart {
	name: string;
	content: string | Uint8Array;
	contentType: string;
	relationships: Record<string, { type: string; partName: string }>;
}

/**
 * A drawing of another document (`carried-drawings.ts`): its relationships keep their ids, which are
 * in its parts too. `image.drawingId` says which drawing of a document it is.
 */
export interface CarriedSource extends SourceDrawing {
	relationships: CarriedPart['relationships'];
	parts: readonly CarriedPart[];
}

export type FindSourceDrawing = (image: InlineImage) => SourceDrawing | CarriedSource | undefined;

/** The drawings that a save moves, by the allocator that all its parts share. */
const moved = new WeakMap<DocPrIdAllocator, FindSourceDrawing>();

export const rememberMoved = (docPrIds: DocPrIdAllocator, find: FindSourceDrawing): void =>
	void moved.set(docPrIds, find);

/** How the opened file wrote `image`, with the drawing as it was read there. */
export const sourceDrawing = (
	docPrIds: DocPrIdAllocator | undefined,
	image: InlineImage,
): ReturnType<FindSourceDrawing> => docPrIds && moved.get(docPrIds)?.(image);

/** Whether the group writer refuses `shape`, or would make a plain group of a canvas. */
const isKeptGroup = ({ groupChildren, sourceOnly, lockedCanvas }: ShapeSpec): boolean =>
	Boolean(sourceOnly || lockedCanvas) ||
	(groupChildren ?? []).some(
		({ picture, chart, shape }) => picture || chart || (shape && isKeptGroup(shape)),
	);

const holdsChart = ({ groupChildren }: ShapeSpec): boolean =>
	(groupChildren ?? []).some(({ chart, shape }) => chart || (shape && holdsChart(shape)));

/** Whether `image` has parts that two drawings cannot share: Word does not open such a file. */
export const hasOwnParts = ({ chart, diagram, shape }: InlineImage): boolean =>
	Boolean(chart || diagram || (shape && holdsChart(shape)));

/** Whether no writer makes all of `image` anew: the model does not describe it, or not whole. */
export const isKeptDrawing = ({ shape, ...image }: InlineImage): boolean =>
	!image.partName &&
	!image.sourceXml &&
	!image.linkedPicture &&
	// One that was not made here has more in its part than the model does.
	!(image.chart && !image.chart.partName) &&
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
 * Whether the file can have a second drawing like the kept drawing `image`: SmartArt and charts have
 * parts of their own, and one that the model says nothing of could be any of its kind.
 */
export const isRepeatable = (image: InlineImage): boolean =>
	isKeptDrawing(image) && !!image.shape && !hasOwnParts(image);
