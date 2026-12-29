import type { VisioShape } from 'ooxml-core/visio';
import type { MeasuredShape, VisioBox } from 'ooxml-core/visio/ui';
import type { ArrowGlyph } from './arrowheads';
import type { Halo } from './render-effects';

/** What was drawn for a shape, for the effects that repeat it. */
export interface Drawn extends MeasuredShape {
	paths: SVGPathElement[];
	/** Those of a custom line pattern, whose fills are as strong as the line. */
	line?: Set<SVGPathElement>;
	/** The wrapper that turned the shape in 3-D. */
	turned?: SVGGElement;
	/** The matrix that turned its text and pictures in 3-D, or would have without `KeepTextFlat`. */
	plane?: string;
	/** The arrowheads on each of its paths. */
	arrows?: ReadonlyMap<SVGPathElement, readonly ArrowGlyph[]>;
	text?: SVGElement;
	/** Its picture, metafile or chart, drawn flat for the shadow. */
	pictures?: () => SVGElement[];
	/** A fully covered picture frame after perspective projection. */
	pictureShadow?: string;
	glow?: Halo;
	/** The filter that softens its edges, for the shadow too. */
	soft?: SVGFilterElement;
	/** Mirrors what it casts in the shadow of a group; what that costs in square inches, and where. */
	mirror?: { draw: (shown: Element) => SVGGElement; area: number; box: VisioBox };
}
export type DrawnShapes = Map<VisioShape, Drawn>;
