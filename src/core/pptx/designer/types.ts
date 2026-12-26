/**
 * The vocabulary of the Designer engine: what it is given, the plans its rules write and the
 * finished ideas it offers. Every length is in slide pixels, like the element model.
 *
 * @module pptx/designer/types
 */
import type { PptxElement, PptxSlide, PptxThemeColorRef } from '../core/types';

/** The kind of arrangement an idea is; the pane groups and names ideas by it. */
export type DesignFamily =
	| 'accentLine'
	| 'titleBand'
	| 'titlePanel'
	| 'pictureFull'
	| 'pictureHalf'
	| 'pictureStrip'
	| 'pictureGrid'
	| 'listColumns'
	| 'listSmartArt'
	| 'process'
	| 'timeline'
	/** An idea of the host's own provider. */
	| 'provider';

/** Why a slide gets no ideas. The pane turns each into a sentence. */
export type NoDesignReason =
	| 'empty'
	| 'tooMuchContent'
	| 'drawnShapes'
	| 'unsupportedContent'
	| 'tooManyPictures'
	| 'pictureTooSmall'
	| 'locked'
	/** The rules ran, but every idea would have clipped, covered or cropped something. */
	| 'noFit'
	/** The work was cancelled, or ran out of time before the first idea. */
	| 'stopped';

/** What the engine reads. Nothing in it is changed. */
export interface DesignInput {
	slide: Pick<PptxSlide, 'elements'> &
		Partial<
			Pick<
				PptxSlide,
				'backgroundColor' | 'backgroundImage' | 'backgroundGradient' | 'backgroundPattern'
			>
		>;
	/**
	 * What the layout and the master draw under the slide, when `slide.elements` leaves it out.
	 * Ideas put no text on it that was not there before; it is never part of an idea.
	 */
	templateElements?: readonly PptxElement[] | undefined;
	width: number;
	height: number;
	/** The slide's resolved theme colours (`themeColorMap`); ideas need them to check contrast. */
	themeColorMap?: Readonly<Record<string, string>> | undefined;
	/** The pixel size of a picture's file, when known. Without it the drawn frame stands in. */
	pictureSize?:
		| ((element: PptxElement) => { width: number; height: number } | undefined)
		| undefined;
	/** Also offer the ideas in the theme's other accent colours (a deck of one slide). */
	hasColorVariants?: boolean | undefined;
	/** The text's language, for month names in a timeline (BCP 47). */
	language?: string | undefined;
}

export interface DesignBox {
	x: number;
	y: number;
	width: number;
	height: number;
}

/** Where one element of the slide goes. */
export interface DesignPlacement extends DesignBox {
	elementId: string;
	/** Fill the box with the picture by cropping it, instead of fitting the picture inside. */
	isCropped?: boolean | undefined;
	/** Draw it behind the coloured areas (a full-slide picture). */
	isBehind?: boolean | undefined;
	/** Text columns. */
	columns?: number | undefined;
	verticalAlign?: 'top' | 'middle' | 'bottom' | undefined;
}

/** A coloured area the idea adds. It is an ordinary, decorative shape. */
export interface DesignDecoration extends DesignBox {
	shape: 'rect' | 'roundRect' | 'ellipse';
	fill: PptxThemeColorRef;
}

/** One arrangement as data: what a rule or a host's provider writes. */
export interface DesignPlan {
	family: DesignFamily;
	/** Tells plans of one family apart; `family:variant` is the idea's id. */
	variant: string;
	place: readonly DesignPlacement[];
	decorate?: readonly DesignDecoration[] | undefined;
	/** Turn this text element into SmartArt of a built-in layout, in the box it is placed in. */
	smartArt?: { elementId: string; layoutId: string } | undefined;
}

export interface DesignIdea {
	id: string;
	family: DesignFamily;
	/** Everything on the slide, back to front. Elements the idea leaves alone are the same objects. */
	elements: PptxElement[];
	/**
	 * The text element the caller converts with Convert to SmartArt before showing or applying the
	 * idea. The layouts are a large download, so this engine only names one.
	 */
	smartArt?: { elementId: string; layoutId: string } | undefined;
	/** Ids of the shapes the idea adds: temporary until `applyDesignIdea` gives them real ones. */
	addedIds: string[];
	/** Higher is better; only for ordering. */
	score: number;
}

export interface DesignResult {
	ideas: DesignIdea[];
	/** Set only when there are no ideas. */
	reason?: NoDesignReason | undefined;
	/** The time ran out before every rule was tried. */
	isPartial: boolean;
}

/** Name of the shapes an idea adds. A later idea for the same slide replaces them. */
export const DESIGN_DECORATION_NAME = 'Design Element';
