// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// A drawing shape (`wps:wsp` with a preset geometry): what the editor draws, edits and writes. The
// geometry, fill and outline are the format-neutral DrawingML types, so the same readers and
// writers serve every format.
import type {
	DrawingColor,
	DrawingEffectList,
	DrawingFill,
	DrawingLine,
	DrawingPath,
} from '../drawingml/index';
import type { CHART_GRAPHIC_URI, CHARTEX_GRAPHIC_URI, DocxChart } from './chart';
import type { TextBoxContent } from './inline-model';

/** One child of a WordprocessingML group (`wpg:wgp`), in group-child pixel space. */
export type GroupShapeChild = {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
	identity?: { id: string; name: string };
	/** Which element of the group's XML this child was read from or is written as (its index
	 * among them), so an edit to one member patches only that element. */
	sourceIndex?: number;
} & (
	| { shape: ShapeSpec; textBoxContent?: TextBoxContent; chart?: never; picture?: never }
	| {
			chart: DocxChart;
			graphicUri: typeof CHART_GRAPHIC_URI | typeof CHARTEX_GRAPHIC_URI;
			altText?: string;
			shape?: never;
			textBoxContent?: never;
			picture?: never;
	  }
	| { picture: GroupPicture; shape?: never; chart?: never; textBoxContent?: never }
);

/** A picture (`pic:pic`) inside a group or canvas: its part, crop, turn and border. */
export type GroupPicture = Pick<
	import('./inline-model').InlineImage,
	| 'relId'
	| 'partName'
	| 'contentType'
	| 'pictureFill'
	| 'transform'
	| 'outline'
	| 'geometry'
	| 'effects'
	| 'altText'
> & {
	/** The outline of the VML shape the picture fills, when no preset has it: it is cut to it. */
	fillPaths?: DrawingPath[];
	/** The picture repeats over the outline instead of being stretched to its box. */
	tile?: PictureTile;
};

/** The first tile of a picture that repeats over a shape, in pixels of the shape's box. */
export interface PictureTile {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
}

/** A smaller tile is no picture, only work for the painter. */
const MIN_TILE_PX = 1;
const MAX_TILE_PX = 100_000;

/** A tile that can be painted, or undefined: a co-author can send any value. */
export function pictureTile(value: PictureTile): PictureTile | undefined {
	const { xPx, yPx, widthPx, heightPx } = value;
	const sides = [widthPx, heightPx].every(
		(side) => Number.isFinite(side) && side >= MIN_TILE_PX && side <= MAX_TILE_PX,
	);
	const placed = [xPx, yPx].every(
		(offset) => Number.isFinite(offset) && Math.abs(offset) <= MAX_TILE_PX,
	);
	return sides && placed ? { xPx, yPx, widthPx, heightPx } : undefined;
}

/** More text than any legacy WordArt holds, which is measured line by line; a longer one is not drawn. */
export const MAX_TEXT_PATH_CHARS = 4096;
export const MAX_TEXT_PATH_LINES = 64;

/** Legacy WordArt: the text a VML shape (`v:textpath`) stretches over its box. */
export interface ShapeTextPath {
	lines: string[];
	fontFamily?: string;
	bold?: true;
	italic?: true;
	/** Where a shorter line sits; centred when absent. */
	align?: 'left' | 'right';
	/** The room above and below the letters is left out of the stretch. */
	trim?: true;
}

export interface ShapeSpec {
	/** `a:prstGeom/@prst`, e.g. `rect`, `roundRect`, `rightArrow`, `line`. */
	preset: string;
	/** The shape comes from a legacy VML drawing. */
	legacyVml?: true;
	/** Source-backed custom geometry; retained verbatim through formatting and resize edits. */
	customGeometryXml?: string;
	/** Literal VML freeform geometry. The original VML remains in the source document. */
	vmlPaths?: DrawingPath[];
	/** Legacy WordArt drawn in place of the shape's own outline. */
	textPath?: ShapeTextPath;
	/** Child shapes when this drawing is a `wpg:wgp` group. */
	groupChildren?: GroupShapeChild[];
	/** The group contains only supported geometry with no child metadata to discard. */
	groupCanUngroup?: boolean;
	/** A source-backed DrawingML locked canvas, kept read-only. */
	lockedCanvas?: true;
	/** Group child coordinate space (`a:xfrm/a:chOff`, `a:chExt`) in CSS pixels. */
	groupExtent?: { xPx: number; yPx: number; widthPx: number; heightPx: number };
	/** `a:avLst` guide values by name (Word's yellow handles), in the guide's own units. */
	adjustments?: Record<string, number>;
	/** `spPr` fill. Undefined takes the shape style's fill (`fillRef`, or the default accent). */
	fill?: DrawingFill;
	/** The one-based style matrix fill reference (`wps:style/a:fillRef`), resolved at paint time. */
	fillRef?: { index: number; color?: DrawingColor };
	/** Explicit outline overrides from `spPr/a:ln`. */
	line?: DrawingLine;
	/** The one-based style matrix outline reference (`wps:style/a:lnRef`). */
	lineRef?: { index: number; color?: DrawingColor };
	/** `spPr/a:effectLst` (outer shadows and other DrawingML effects). */
	effects?: DrawingEffectList;
	/** The one-based style matrix effect reference, resolved at paint time. */
	effectRef?: { index: number; color?: DrawingColor };
	/** `wps:style/a:fontRef` colour: the colour of the shape's text where its runs set none. */
	fontColor?: DrawingColor;
	/** Paragraphs of text inside the shape (`wps:txbx`). */
	text?: string[];
	/** Uniform direct size of a grouped shape's runs, in points. */
	groupTextSizePt?: number;
	/**
	 * `RRGGBB`: the one `w:color` every run of the shape's plain text sets, written back on its
	 * runs when the text is rewritten. Absent when the runs set none.
	 */
	textColor?: string;
	/** The shape's spPr holds only what this model writes, so fill, outline, size, geometry and wrap can change. */
	editable?: boolean;
	/** The shape's text is plain paragraphs of plain runs, so it can be edited. */
	textEditable?: boolean;
	/** Counterclockwise-free `a:xfrm/@rot` in degrees, read and kept; drawn rotated. */
	rotation?: number;
	flipH?: boolean;
	flipV?: boolean;
}

/** Office's default shape colours: the theme's first accent, and the same darkened by half. */
export const DEFAULT_SHAPE_FILL = '#4472C4';
export const DEFAULT_SHAPE_LINE = '#2F528F';
/** The default outline is 1 pt (12700 EMU). */
export const DEFAULT_SHAPE_LINE_EMU = 12700;

/** A shape in Word's default style, ready to place. */
export function newShape(preset: string): ShapeSpec {
	return {
		preset,
		effectRef: { index: 2, color: { kind: 'scheme', value: 'accent1', transforms: [] } },
		editable: true,
		textEditable: true,
	};
}

/** Whether the preset is an open line or connector: no fill, drawn as an outline only. */
export const isLinePreset = (preset: string): boolean =>
	/^(line|straightConnector1|bentConnector\d|curvedConnector\d)$/.test(preset);
