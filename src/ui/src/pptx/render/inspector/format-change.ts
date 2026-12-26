/**
 * The intended change behind a formatting patch. A patch holds finished values, so on its own it
 * cannot say what the user changed; a builder records that here, and whoever applies the patch can
 * make the same change on another element ({@link planFormatFanOut}) or over the text being typed
 * right now (`liveTextFormatPatch`).
 *
 * @module render/inspector/format-change
 */
import type {
	PptxElement,
	PptxImageLayout,
	PptxThemeColorRef,
	ShapeStyle,
	TextStyle,
} from 'ooxml-core/pptx';

/** What a command that rewrites the text body does to one element; empty when nothing. */
export type TextRewrite = (element: PptxElement) => Partial<PptxElement>;

/** The picture of a fill: its bytes or loaded URL and its placement, never a part or relationship. */
export type PictureFill = Pick<
	ShapeStyle,
	'fillImageUrl' | 'fillImageMode' | 'fillImageLayout' | 'fillImageRotWithShape'
>;

/** The intended change of a formatting edit. */
export interface FormatChange {
	/** Shape-style fields as the control set them (a key present with `undefined` clears it). */
	readonly shapeStyle?: Partial<ShapeStyle> | undefined;
	/** A shape bevel to give to each element, which keeps the rest of its 3-D format. */
	readonly bevel?: Partial<NonNullable<ShapeStyle['shape3d']>>;
	/** A picture fill to give to the others; the element it comes from keeps its own. */
	readonly pictureFill?: PictureFill;
	/** An outline colour pick, evaluated per element (a shape with no line gets one). */
	readonly stroke?: { readonly color: string; readonly ref?: PptxThemeColorRef | undefined };
	/** Text-style fields: run properties reach every run, body properties the body. */
	readonly textStyle?: Partial<TextStyle>;
	/** Top-level fields every element has (`x`, `y`, `width`, `height`, `rotation`, flips, `opacity`). */
	readonly geometry?: Record<string, unknown>;
	/** Picture fields: `cropLeft`/`Top`/`Right`/`Bottom` and `cropShape`. */
	readonly crop?: Record<string, unknown>;
	/** The placement fields that changed in a tiled or stretched picture; none is a switch to it. */
	readonly pictureLayout?:
		| { readonly mode: 'tile' | 'stretch'; readonly fields?: PptxImageLayout | undefined }
		| undefined;
	/** Picture effects to merge; `null` removes them all (Reset Picture). */
	readonly imageEffects?: Record<string, unknown> | null;
	readonly shapeAdjustments?: Record<string, number> | undefined;
	readonly shapeType?: string;
	/** A list or Change Case command, made on each element's own text (`text-rewrite.ts`). */
	readonly rewrite?: TextRewrite;
}

/** The change behind each described patch; a copied patch has none. */
const describedChanges = new WeakMap<object, FormatChange>();

/** The change `patch` was described with, if any. */
export function formatChangeOf(patch: object): FormatChange | undefined {
	return describedChanges.get(patch);
}

/** Remember `change` as what `patch` does. */
export function describeFormatPatch<P extends object>(patch: P, change: FormatChange): P {
	describedChanges.set(patch, change);
	return patch;
}

/** `next`, a rebuilt copy of the patch `from`, still described by the same change. */
export function keepFormatChange<P extends object>(from: object, next: P): P {
	const change = describedChanges.get(from);
	return change ? describeFormatPatch(next, change) : next;
}
