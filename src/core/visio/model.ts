import type { SignatureSummary } from '../opc/signature/state';
import type { VbaDescriptor } from '../opc/vba-part';
import type { VisioPageLayout } from './page-layout';
import type {
	VisioAction,
	VisioControl,
	VisioScratchRow,
	VisioTabStop,
	VisioUserCell,
} from './shape-sections-types';
import type { VisioDocumentProtection } from './document-protection';
import type { VisioSnapGlue } from './snap-glue';
import type { ChartViewModel } from '../chart/index';
import type { VisioForeignVector } from './foreign-vector';
import type { VisioHyperlink, VisioShapeData } from './shape-metadata';
import type { VisioComment } from './comments';
import type { VisioValidation } from './validation';
import type { VisioBevel, VisioContour, VisioExtrusion, VisioRotation3d } from './bevel-3d';
export type { VisioComment } from './comments';
import type { VisioDataRecordset } from './data-recordsets';

/** Visio's internal distance unit is the inch; angles are radians. */
export type VisioMatrix = readonly [number, number, number, number, number, number];
export interface VisioDiagnostic {
	code: string;
	severity: 'info' | 'warning';
	message: string;
	part?: string;
	pageId?: string;
	shapeId?: string;
}
/** How an open path's end row is drawn, which decides how an arrowhead sets the line back. */
export type VisioGeometryEnd = 'line' | 'curve' | 'polyline';
export interface VisioGeometry {
	/** SVG path data in local, y-up, inch coordinates. No untrusted markup. */
	path: string;
	fill: boolean;
	stroke: boolean;
	/**
	 * Kinds of the first and last drawing rows, present only when the path data alone cannot
	 * tell them (a NURBS or spline row drawn as straight pieces, or a PolylineTo row).
	 */
	ends?: readonly [VisioGeometryEnd, VisioGeometryEnd];
	/** Custom patterns (a cell with `USE("master")`) as outlines; absent when none is drawn. */
	pattern?: VisioGeometryPattern;
}
/** One painted outline of a custom pattern: path data as for the geometry, in a style of its own. */
export interface VisioPatternPaint {
	path: string;
	/** The outlines of the path cut holes where they overlap. */
	evenOdd?: boolean;
	style: VisioStyle;
}
/** What the custom patterns of a shape draw for one geometry section. */
export interface VisioGeometryPattern {
	/** The line, with its jumps, cut back for custom line ends. */
	path?: string;
	/** In place of the fill, to be clipped to the geometry. */
	fill?: VisioPatternPaint[];
	/** In place of the line. */
	line?: VisioPatternPaint[];
	/** Over the line: repeats along an annotated line, and line ends. */
	over?: VisioPatternPaint[];
}
/** What custom patterns take of the limits of a drawing. */
export interface VisioPatternUse {
	work: number;
	/** Outlines, gradient stops as painted, and characters of path data. */
	paints: number;
	stops: number;
	characters: number;
	/** The size of the page as SVG without its patterns, and what they add to it. */
	plain: number;
	output: number;
	/** A pattern was left out: it is too much for one shape or page, or for the drawing as a whole. */
	omitted?: 'page' | 'drawing';
	/** A pattern needs cells on another page. An edit there can change this page too. */
	crossPage?: boolean;
}
export interface VisioGradientPaint {
	stops: { offset: number; color: string; opacity: number }[];
	/** Native opaque two-stop interpolation; source stops remain unchanged. */
	interpolation?: 'sigma-gamma22';
	/** What a line gradient spans without the line's width, or a turned rectangular one, in inches. */
	bounds?: readonly [x: number, y: number, width: number, height: number];
	/** A line gradient that spans the outline alone, and goes back through its colors past that. */
	inside?: boolean;
}
export interface VisioLinearGradient extends VisioGradientPaint {
	type: 'linear';
	/** Local y-up inches, or normalized coordinates when boundingBoxAngle is present. */
	start: readonly [number, number];
	end: readonly [number, number];
	/** Rotation in local y-up degrees around the normalized bounding-box center. */
	boundingBoxAngle?: number;
}
export interface VisioRadialGradient extends VisioGradientPaint {
	type: 'radial';
	/** Normalized local y-up object-bounding-box coordinates. */
	center: readonly [number, number];
	radius: number;
	/** Absent uses normalized bounds; local uses y-up inches and a circular radius. */
	coordinateSpace?: 'local';
	/** The radius along y when it differs, for local coordinates. */
	radiusY?: number;
}
export interface VisioGradientRegion {
	/** Normalized local y-up triangle vertices; endpoint space comes from the owning paint. */
	points: readonly (readonly [number, number])[];
	start: readonly [number, number];
	end: readonly [number, number];
	/** Native clockwise SVG rotation in degrees, retained for exact rasterization. */
	angle: number;
}
export interface VisioRegionGradient extends VisioGradientPaint {
	type: 'regions';
	/** Shape uses normalized y-up endpoints shared by every triangle; absent uses triangle bounds. */
	coordinateSpace?: 'shape';
	regions: VisioGradientRegion[];
	/** How the bounds are turned in the shape, for one that is upright on the page. */
	turn?: VisioMatrix;
}
export type VisioFillGradient = VisioLinearGradient | VisioRadialGradient | VisioRegionGradient;
export interface VisioFillPattern extends VisioImage {
	/** Physical tile dimensions in local inches; bytes encode a normalized 8-by-8 PNG. */
	width: number;
	height: number;
	bytes: Uint8Array;
	/** From the lower left of a tile to the shape, for a picture inside a custom pattern. */
	place?: VisioMatrix;
}
/** A shape shadow. Offsets are page inches with Y up; blur is a radius in inches. */
export interface VisioShadow {
	color: string;
	opacity: number;
	offsetX: number;
	offsetY: number;
	blur: number;
	/** The size of the shadow, from 0 to 2, where it is not that of the shape; of a slanted one its height. */
	scale?: number;
	/** A shadow that is slanted by this angle, in radians to the right, about its lowest point. */
	oblique?: number;
	/** Painted on the shape, where a moved and blurred copy of it leaves it uncovered. */
	inner?: true;
	/** Set on a group whose shadow is that of all it draws, its members and their shadows. */
	group?: true;
}
/** A glow around the shape outline; size is the glow radius in inches. */
export interface VisioGlow {
	color: string;
	opacity: number;
	size: number;
}
/** A mirrored copy below the shape, fading from `opacity` to clear over `size` of its height. */
export interface VisioReflection {
	opacity: number;
	/** Fraction (0-1] of the shape height shown. */
	size: number;
	/** Gap below the shape and blur radius, in inches. */
	distance: number;
	blur: number;
}
export interface VisioStyle {
	fill: string;
	/** Supported normalized gradient; fill remains the solid fallback color. */
	fillGradient?: VisioFillGradient;
	fillPattern?: VisioFillPattern;
	/** Cached source paint properties, independent of gradient/tile render multipliers. */
	fillPatternIndex?: number;
	fillForegroundOpacity?: number;
	fillBackgroundColor?: string;
	fillBackgroundOpacity?: number;
	lineColor: string;
	/** Saved gradient paint; lineColor remains the fallback and arrow-marker color. */
	lineGradient?: VisioFillGradient;
	lineWidth: number;
	/** Normalized SVG-compatible cap; absent means the effective cap is unresolved. */
	lineCap?: 'round' | 'butt' | 'square';
	/** CompoundType: 1 double, 2 thick and thin, 3 thin and thick, 4 triple; absent for a plain line. */
	lineCompound?: number;
	/** Effective ShapeSheet line pattern; 0 is no line, 1 is solid (also invalid-cache fallback). */
	linePattern: number;
	/** Alternating dash/gap lengths in stroke-width multiples, not inches.
	 * Native built-ins 2-23 use cap-aware spacing (2-6 entries, each 0-40).
	 * Absent for solid, invisible or unresolved patterns. Consumers scale by lineWidth,
	 * substituting lineDashDotLength for zero-length square-cap dots when present.
	 */
	lineDash?: readonly number[];
	/** Physical inches used for zero-length square-cap dots in native built-in dashes. */
	lineDashDotLength?: number;
	/** Cached LineColorTrans opacity, independent of gradient rendering. */
	lineColorOpacity?: number;
	fillOpacity: number;
	lineOpacity: number;
	/** Visio arrowhead codes. Consumers must report unsupported arrow variants. */
	startArrow: number;
	endArrow: number;
	startArrowSize?: number;
	endArrowSize?: number;
	/** Saved corner rounding radius in inches (already applied to the geometry); absent when 0. */
	rounding?: number;
	shadow?: VisioShadow;
	glow?: VisioGlow;
	/** Soft edge radius in inches. */
	softEdges?: number;
	reflection?: VisioReflection;
	/** Saved top bevel (Visio types 1-12); drawn as an approximate lighting overlay. */
	bevel?: VisioBevel;
	/** Extrusion depth and colour; drawn as the side faces of the projected shape. */
	extrusion?: VisioExtrusion;
	/** Contour outline around the 3-D shape. */
	contour?: VisioContour;
	/** Saved 3-D rotation; projected with perspective when the field of view is set. */
	rotation3d?: VisioRotation3d;
}
export interface VisioTextRun {
	text: string;
	fontFamily: string;
	/** Another font the text names, `Char.AsianFont` or `ComplexScriptFont`, for when it is missing. */
	fallbackFont?: string;
	fontSize: number;
	color: string;
	/** Native character color alpha, including a single colored layer override. */
	opacity?: number;
	bold: boolean;
	italic: boolean;
	underline: boolean;
	/** Char.Strikethru, one line; omitted or false without it. */
	strikethrough?: boolean;
	/** Char.DblUnderline, Char.DoubleStrikethrough and Char.Overline; omitted when off. */
	doubleUnderline?: true;
	doubleStrikethrough?: true;
	overline?: true;
	/** Char.Letterspace in inches; omitted when zero. */
	letterSpacing?: number;
	/** Char.FontScale, the width of the letters as a share of their own; omitted at 1. */
	fontScale?: number;
	/** Char.Pos; omitted for normal baseline text. */
	position?: 'superscript' | 'subscript';
	/** Char.Case display transform; the stored text keeps its own case. */
	textCase?: 'all-caps' | 'initial-caps' | 'small-caps';
	/** Char.LangID, a Windows language identifier; omitted when unset or zero. */
	language?: number;
	/** Char.AsianFont, on a run that has Chinese, Japanese or Korean characters. */
	asianFontFamily?: string;
	/**
	 * How much of the font size Visio puts above the baseline, the rest being below it: for the font,
	 * and for those that ideographs, kana (with full-width forms and Asian punctuation) and Hangul are
	 * drawn in. Only on the runs of a text that mixes fonts, and only for the fonts this is known of.
	 */
	ascent?: number;
	hanAscent?: number;
	kanaAscent?: number;
	hangulAscent?: number;
	/** The size of superscript or subscript and how far it is above the baseline, by font size. */
	positionSize?: number;
	positionShift?: number;
	/**
	 * Where Visio draws lines at the letters of the font, and at ideographs, kana and Hangul where the
	 * run has any. Only on the runs that have such a line, and on those of vertical text.
	 */
	letterLines?: VisioLetterLines;
	hanLines?: VisioLetterLines;
	kanaLines?: VisioLetterLines;
	hangulLines?: VisioLetterLines;
}
/**
 * By font size: how far the middle of an underline is below the baseline and its thickness, how far
 * the middle of a strikethrough is above it and its thickness, and how far the middle of an overline,
 * as thick as the underline, is above it. For vertical text: how far beside the middle of the line,
 * towards the one after it, the baseline of turned letters is, and the baseline its lines go by. For a
 * Chinese, Japanese or Korean font also how far beside it the left edge of an upright character is, how
 * far the baseline of that is below the top of its cell, and how high the cell is.
 */
export type VisioLetterLines = readonly [
	underline: number,
	thickness: number,
	strike: number,
	strikeThickness: number,
	overline: number,
	turned: number,
	middle: number,
	left?: number,
	baseline?: number,
	cell?: number,
];
/** A text field's span in plainText. Display text is evaluated where supported. */
export interface VisioTextField {
	start: number;
	end: number;
	/** The cached text stored in the source <fld> element (source-backed edits compare it). */
	cached: string;
	/** The Field row's Value formula, when it has one. */
	formula?: string;
	/** Source Field row identity and cache proof for local atomic edits. */
	index?: string;
	format?: string;
	sourceKey?: string;
	/** Proven local static edit profile; writer still verifies dependencies and source freshness. */
	editable?: boolean;
}
export interface VisioParagraph {
	/** UTF-16 offsets into plainText. End excludes the paragraph's newline. */
	start: number;
	end: number;
	horizontalAlign: 'left' | 'center' | 'right' | 'justify' | 'distributed';
	indentLeft: number;
	indentRight: number;
	indentFirst: number;
	spaceBefore: number;
	spaceAfter: number;
	/** Exact values are inches; multiples scale the largest font size on the line. */
	lineSpacing: { kind: 'multiple' | 'exact'; value: number };
	direction: 'ltr' | 'rtl';
	bullet?: {
		text: string;
		fontFamily: string;
		fontSize: number;
		/** TextPosAfterBullet in inches: a tab stop for the text, measured from the left margin. */
		offset: number;
		/**
		 * The character and font Visio draws a built-in bullet with; `text` is its Unicode likeness.
		 * Unlike a character of the user's own, it is never bold or italic.
		 */
		glyph?: { text: string; fontFamily: string };
		/** As `VisioTextRun.ascent`, for the font Visio draws the bullet with. */
		ascent?: number;
	};
	/** Tab stops of the Tabs row in effect, sorted by position; absent when the row has none. */
	tabs?: VisioTabStop[];
}
export interface VisioText {
	/** Saved HideText cache: keep the text editable, but omit it when drawing or printing. */
	hidden?: true;
	/** Logical displayed text. VSDX excludes its stored terminal paragraph marker. */
	plainText: string;
	/** Default character styles, including for an empty text block. */
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strikethrough?: boolean;
	/** Default character extras (Char row 0), as on VisioTextRun. */
	doubleUnderline?: true;
	doubleStrikethrough?: true;
	overline?: true;
	letterSpacing?: number;
	fontScale?: number;
	position?: 'superscript' | 'subscript';
	textCase?: 'all-caps' | 'initial-caps' | 'small-caps';
	language?: number;
	/** Text painting stored in application-defined User cells on the shape. */
	outline?: string;
	shadow?: boolean;
	glow?: boolean;
	/** Optional backdrop behind laid-out text, not the complete shape rectangle. */
	backgroundColor?: string;
	backgroundOpacity?: number;
	runs: VisioTextRun[];
	paragraphs?: VisioParagraph[];
	/** Text fields (<fld>), in text order. Omitted when the text has none. */
	fields?: VisioTextField[];
	fontFamily: string;
	fallbackFont?: string;
	fontSize: number;
	color: string;
	opacity?: number;
	horizontalAlign: 'left' | 'center' | 'right' | 'justify';
	verticalAlign: 'top' | 'middle' | 'bottom';
	/**
	 * TextDirection: the lines run from the top to the bottom of the box and follow each other from
	 * its right to its left. `verticalAlign: 'top'` is at the right (`visioVerticalFrame`).
	 */
	vertical?: true;
	/** Local text box transform (y-up), dimensions and margins in inches. */
	transform: VisioMatrix;
	width: number;
	height: number;
	margins: { left: number; right: number; top: number; bottom: number };
	/** DefaultTabStop in inches; omitted when it is Visio's 0.5. */
	defaultTabStop?: number;
}
export interface VisioPlacedForeignVector {
	vector: VisioForeignVector;
	x: number;
	y: number;
	width: number;
	height: number;
	opacity: number;
}
export interface VisioImage {
	mimeType: 'image/png' | 'image/jpeg' | 'image/gif' | 'image/bmp' | 'image/svg+xml';
	/**
	 * The format of the picture the shape stores, when what is drawn differs: a converted TIFF or
	 * BMP, a metafile, or the SVG original kept beside the PNG that desktop Visio shows.
	 */
	sourceMimeType?: 'image/tiff' | 'image/bmp' | 'image/png' | 'image/x-emf';
	/** Validated browser-renderable bytes shared between instances. Consumers must not modify them. */
	bytes: Uint8Array;
	pixelWidth: number;
	pixelHeight: number;
	opacity?: number;
	/**
	 * Picture Format > Brightness and Contrast, 0 to 1 (0.5 neutral), and Gamma, 1/32 to 1000
	 * (1 neutral); absent means neutral. `visioPictureTone` says what they do to a colour.
	 */
	brightness?: number;
	contrast?: number;
	gamma?: number;
	/**
	 * Format Picture > Blur, Sharpen and Denoise, 0 to 1; absent means 0. `bytes` is the picture
	 * without them: the viewer works them out when it paints it (`loadVisioPictureFilters`).
	 */
	blur?: number;
	sharpen?: number;
	denoise?: number;
	/** Optional placement in local y-up inches, defaulting to the shape bounds. */
	x?: number;
	y?: number;
	width?: number;
	height?: number;
}
/**
 * An Excel chart embedded as an OLE object (Insert > Chart). Draw `chart` with
 * `renderChartSvg(chart, width, height)`; `bytes` is the whole workbook, kept so the chart can be
 * edited and put back. Placement is in local y-up inches and defaults to the shape bounds.
 */
export interface VisioEmbeddedObject {
	/** ForeignData ObjectType as written, when it is a number. */
	objectType?: number;
	bytes: Uint8Array;
	chart: ChartViewModel;
	/** True when the embedded chart came from an Office 2016+ ChartEx (`cx:chartSpace`) part. */
	chartEx?: boolean;
	opacity?: number;
	x?: number;
	y?: number;
	width?: number;
	height?: number;
}
/** What an embedded OLE object's part holds. */
export type VisioOleObjectFormat =
	| 'docx'
	| 'xlsx'
	| 'pptx'
	| 'vsdx'
	| 'macro-enabled'
	/** A binary OLE container (`oleObject*.bin`): a package object, a PDF, another program's data. */
	| 'ole'
	/** A form control (ActiveX), such as a button or a check box. */
	| 'control'
	| 'other';
/**
 * Any other embedded OLE object (Insert > Object): drawn from its saved preview (the shape's
 * `image` or `foreignVector`) and kept byte for byte. Its bytes are read on demand from `part`.
 */
export interface VisioOleObject {
	part: string;
	format: VisioOleObjectFormat;
	fileName: string;
	/** ForeignData ShowAsIcon: the saved preview is the object's icon rather than its content. */
	showAsIcon: boolean;
	/** Why the object cannot be opened here, when it cannot. */
	refusal?: string;
}
export interface VisioLayer {
	id: string;
	name: string;
	visible: boolean;
	printable: boolean;
	locked: boolean;
	color?: string;
	/** The palette index `color` is saved as; absent for a color saved by value. */
	colorIndex?: number;
	colorOpacity?: number;
}
/** Summary of normalized layer Print flags, not a shape printing decision or mixed-layer policy. */
export type VisioLayerPrintSummary =
	| 'unlayered'
	| 'all-enabled'
	| 'all-disabled'
	| 'mixed'
	| 'unknown';
/** Saved reasons retained independently so display overrides cannot reveal intrinsic hiding. */
export interface VisioShapeVisibility {
	layerHidden: boolean;
	/** Guides are hidden by this renderer, but can be printable in Visio. */
	guide: boolean;
	/** Legacy shape-level NoShow compatibility flag, not Geometry.NoShow. Missing means unknown. */
	noShow?: boolean;
	layerPrintSummary: VisioLayerPrintSummary;
	/**
	 * Cached NonPrinting only. Missing or unusable caches remain unknown.
	 * https://learn.microsoft.com/en-us/office/client-developer/visio/nonprinting-cell-miscellaneous-section
	 */
	nonPrinting?: boolean;
}
/** The texts Visio's Shape Name dialog keeps with a shape. */
export interface VisioShapeSpecial {
	data1?: string;
	data2?: string;
	data3?: string;
	/** The help file and topic (HelpTopic). */
	help?: string;
	copyright?: string;
}
type VisioTextPaint = Pick<VisioTextRun, 'color' | 'opacity'>;
/** The paint of a shape without the color of its layer. `runs` goes with those of the text. */
export interface VisioOwnPaint {
	style: VisioStyle;
	text: VisioTextPaint & Pick<VisioText, 'backgroundColor' | 'backgroundOpacity'>;
	runs: VisioTextPaint[];
}
export interface VisioShape {
	id: string;
	name: string;
	/** Universal name and persistent GUID, when explicitly recorded on the instance. */
	nameU?: string;
	uniqueId?: string;
	kind: 'shape' | 'group' | 'connector' | 'foreign';
	/** Cached group data ordering: 0 hides own data, 1 behind members, 2 in front. */
	groupDisplayMode?: 0 | 1 | 2;
	width: number;
	height: number;
	/** Local y-up coordinates to parent y-up coordinates. */
	transform: VisioMatrix;
	/** Saved parent-space pin in physical page inches and counterclockwise radians.
	 * Optional for older/manually constructed scenes; never infer a pin from a bounds center.
	 */
	rotation?: { pinX: number; pinY: number; angle: number };
	/** Saved flips. `transform` includes them; the letters of the text are not mirrored by them. */
	flipX?: boolean;
	flipY?: boolean;
	geometry: VisioGeometry[];
	style: VisioStyle;
	text: VisioText;
	/**
	 * Only on a shape painted in the color of its layer, which `style` and `text` then hold: the
	 * paint its own cells give it, for reading its formatting (`visioOwnPaint`).
	 */
	ownPaint?: VisioOwnPaint;
	/**
	 * Saved display suppression of what this shape itself draws. Its members are hidden too unless
	 * only its layers hide it (`visioHidesMembers`).
	 */
	hidden: boolean;
	/** Additive metadata. Older or manually constructed scenes may omit it. */
	visibility?: VisioShapeVisibility;
	children: VisioShape[];
	masterId?: string;
	layerIds?: string[];
	image?: VisioImage;
	/**
	 * The outline `image` or `foreignVector` is cut to instead of the shape's frame: SVG path data
	 * in local y-up inches, filled by the even-odd rule. Absent means the frame.
	 */
	pictureClip?: string;
	embeddedObject?: VisioEmbeddedObject;
	/** An embedded OLE object that is not a chart: what it holds and whether it opens. */
	oleObject?: VisioOleObject;
	foreignVector?: VisioPlacedForeignVector;
	shapeData?: VisioShapeData[];
	/** Controls rows: the yellow handles of the shape, in local y-up inches. */
	controls?: VisioControl[];
	/** Actions rows: the shape's right-click menu entries. */
	actions?: VisioAction[];
	/** User-defined cells (User section). */
	userCells?: VisioUserCell[];
	/** Scratch rows (Scratch section). */
	scratch?: VisioScratchRow[];
	hyperlinks?: VisioHyperlink[];
	/** Cached Comment cell text, which Visio shows as the shape's ScreenTip. Inert plain text. */
	screenTip?: string;
	/** Native User.visAltText title, distinct from the hover ScreenTip. */
	accessibilityTitle?: string;
	/** Native User.visAltDescription text for assistive technology. */
	alternativeText?: string;
	/** A container or callout (User.msvStructureType) with its members or target, when known. */
	structure?: VisioShapeStructure;
	/** Connection rows in local y-up coordinates; `index` is the zero-based row IX. */
	connectionPoints?: VisioConnectionPoint[];
	/** A 1D shape's begin and end points in local y-up coordinates. */
	lineEnds?: { begin: VisioLocalPoint; end: VisioLocalPoint };
	/** A dynamic connector's route from its ShapeRouteStyle and ConLineRouteExt caches. */
	connectorRoute?: 'right-angle' | 'straight' | 'curved';
	/** A connector's own ShapeRouteStyle when it names one; without it the page's style applies. */
	connectorStyle?: number;
	/** Connector override: 0 page default, 1 arc, 2 gap, 3 square, 4-9 polygon. */
	lineJumpStyle?: number;
	/** Connector jump policy: 0 page, 1 never, 2 always, 3 other connector, 4 neither. */
	lineJumpCode?: number;
	/** 0 page default, 1 up/left, 2 down/right, in page coordinates. */
	lineJumpDirectionX?: number;
	lineJumpDirectionY?: number;
	/**
	 * A two-dimensional shape Visio lays out and routes around (ObjType 1). Visio marks a shape
	 * placeable when a dynamic connector is glued to it; right-angle connectors avoid these only.
	 */
	placeable?: boolean;
	/** The texts of Visio's Shape Name dialog, inherited ones included; absent when none is set. */
	special?: VisioShapeSpecial;
	/** The locks of Visio's Protection dialog that are set, inherited ones included; absent when none. */
	locks?: VisioShapeLocks;
}
/** Each lock is one Lock cell of the Protection section (`shape-locks.ts`). */
export interface VisioShapeLocks {
	width?: boolean;
	height?: boolean;
	aspect?: boolean;
	moveX?: boolean;
	moveY?: boolean;
	rotate?: boolean;
	begin?: boolean;
	end?: boolean;
	text?: boolean;
	format?: boolean;
	select?: boolean;
	delete?: boolean;
	groupFormat?: boolean;
	themeColors?: boolean;
	themeEffects?: boolean;
	themeConnectors?: boolean;
	themeFonts?: boolean;
	themeIndex?: boolean;
}
export interface VisioLocalPoint {
	x: number;
	y: number;
}
export interface VisioConnectionPoint extends VisioLocalPoint {
	index: number;
	/** True when the row comes from the shape's master rather than the shape itself. */
	inherited: boolean;
}
/** The options a cross-functional flowchart frame records (Design and Arrange tabs). */
export interface VisioSwimlaneFrameOptions {
	direction: 'horizontal' | 'vertical';
	showTitle: boolean;
	showSeparators: boolean;
	rotateLabels: boolean;
	style: number;
}
export type VisioSwimlaneRole =
	/** `native`: Visio's own frame (no marker row of this editor), whose masters lay the chart out. */
	| { role: 'frame'; options: VisioSwimlaneFrameOptions; native?: true }
	| { role: 'lane' }
	/** A phase separator: a member of the frame's Phase List. */
	| { role: 'separator' };
/** The Container Format options a container stores as User rows; absent rows mean Visio's defaults. */
export interface VisioContainerOptions {
	/** Visio's margin in inches (User.msvSDContainerMargin). */
	margin?: number;
	/** 0 no automatic resize, 1 expand as needed, 2 always fit to contents (User.msvSDContainerResize). */
	resize?: 0 | 1 | 2;
	/** Lock Container: membership cannot change (User.msvSDContainerLocked). */
	locked?: boolean;
}
export type VisioShapeStructure =
	| {
			type: 'container';
			memberIds: string[];
			/** Set on a cross-functional flowchart's frame, one of its lanes or a phase separator. */
			swimlane?: VisioSwimlaneRole;
			options?: VisioContainerOptions;
	  }
	/**
	 * A Visio list in member order, including a cross-functional flowchart's Swimlane List or
	 * Phase List. `direction` is User.msvSDListDirection (0 left to right, 1 right
	 * to left, 2 top to bottom, 3 bottom to top).
	 */
	| {
			type: 'list';
			memberIds: string[];
			/** Shapes that belong to the list as to a container: they move with it, outside its order. */
			looseMemberIds?: string[];
			direction: number;
			options?: VisioContainerOptions;
			/** Ordinary list whose membership and container options can be edited. */
			editable?: boolean;
			kind?: 'swimlane' | 'phase';
			/** A Swimlane List's Rotate Lane Labels flag (User.visRotateLabel), when it has one. */
			rotateLabels?: boolean;
	  }
	| { type: 'callout'; targetId?: string; leaderId?: string };
export interface VisioConnection {
	fromShapeId: string;
	toShapeId: string;
	fromCell: string;
	toCell: string;
	fromPart?: number;
	toPart?: number;
}
/** Cached Print Properties and drawing scale of a PageSheet. Every field is optional. */
export interface VisioPageSetup {
	/** PageScale and DrawingScale in internal inches: `pageScale` on paper equals `drawingScale`. */
	readonly pageScale?: number;
	readonly drawingScale?: number;
	/** DrawingScale display unit (`FT`, `MM`, ...), as saved. */
	readonly drawingScaleUnit?: string;
	/** PrintPageOrientation: 0 same as printer, 1 portrait, 2 landscape. */
	readonly printPageOrientation?: 0 | 1 | 2;
	/** PaperKind: the Windows DMPAPER code of the printer paper. */
	readonly paperKind?: number;
	/** Print margins in inches (PageLeftMargin and the others), only when all four are cached. */
	readonly margins?: {
		readonly left: number;
		readonly right: number;
		readonly top: number;
		readonly bottom: number;
	};
	/** Print zoom (ScaleX), where 1 prints at 100%. */
	readonly printZoom?: number;
	/** Resolved count inputs only; never used by the legacy display or edit projection. */
	readonly printCountSettings?: Pick<
		VisioPageSetup,
		'paperKind' | 'printPageOrientation' | 'margins' | 'printZoom'
	>;
	/** Separately resolved ScaleY; missing does not imply ScaleX. */
	readonly printZoomY?: number;
	readonly printFitToPages?: boolean;
	readonly printPagesAcross?: number;
	readonly printPagesDown?: number;
	readonly printCenterX?: boolean;
	readonly printCenterY?: boolean;
	/** Count admission only; cached display metadata never grants editing permission. */
	readonly printCountRefusal?: VisioPrintCountRefusal;
}
export type VisioPrintCountRefusal =
	| 'missing-setting'
	| 'invalid-local-setting'
	| 'invalid-document-setting'
	| 'ambiguous-document-sheet'
	| 'ambiguous-page-sheet'
	| 'duplicate-setting'
	| 'dynamic-setting'
	| 'fit-mode'
	| 'unequal-scale'
	| 'unknown-paper'
	| 'printer-orientation'
	| 'centering-unmeasured'
	| 'unusable-drawing-scale'
	| 'unusable-print-area'
	| 'count-budget'
	| 'boundary-precision'
	| 'unsupported-print-style';
/** The theme a page uses, for the Design tab. Colours are `#rrggbb`. */
export interface VisioPageTheme {
	name: string;
	/** Set when the theme part is one of the built-in themes this package writes. */
	builtIn?: string;
	/** Selected variant, 0-3. */
	variant: number;
	/** Accent 1-6. */
	accents: string[];
	/** The theme's Light (`lt1`) and Dark (`dk1`) colours, when it has them. */
	light?: string;
	dark?: string;
	/** Each variant's seven variant colours. */
	variants: string[][];
}
export interface VisioPage {
	id: string;
	accessibilityTitle?: string;
	alternativeText?: string;
	/** Explicit cached drawing page-size modes. Missing or invalid source caches are omitted. */
	drawingSizeType?: number;
	drawingResizeType?: number;
	/** Cached PageScale/DrawingScale. Scene geometry is in physical page inches;
	 * source-backed geometry edits continue to accept drawing inches. Omitted means 1.
	 */
	drawingToPageScale?: number;
	/** @internal What the page's custom patterns take; `mergeVisioPages` adds it up. */
	patternUse?: VisioPatternUse;
	/** Cached print and drawing-scale settings; absent when none are usable. */
	pageSetup?: VisioPageSetup;
	/** Stored line jump, grid and ruler cells; `visioPageLayout(page)` adds Visio's defaults. */
	layout?: Partial<VisioPageLayout>;
	name: string;
	/** Page name used in universal ShapeSheet formulas, when different from the displayed name. */
	nameU?: string;
	width: number;
	height: number;
	isBackground: boolean;
	backgroundPageId?: string;
	shapes: VisioShape[];
	connectors: VisioConnection[];
	layers?: VisioLayer[];
	theme?: VisioPageTheme;
	/** The built-in theme each scheme (colours, fonts, effects, connectors) of the page comes from. */
	themeSchemes?: Partial<Record<'colors' | 'fonts' | 'effects' | 'connectors', string>>;
}
/** One master of the drawing's document stencil (visio/masters). */
export interface VisioMaster {
	id: string;
	/** The local name, or the universal one when there is none. */
	name: string;
	nameU?: string;
	/** The master page size in inches. */
	width: number;
	height: number;
	/** Top-level shapes in the master; an instance inherits the only one. */
	rootCount: number;
	/** A 1-D master (a connector or a line), which is glued or stretched rather than dropped. */
	oneDimensional: boolean;
	/**
	 * A 1-D master whose transform follows its ends the way Visio's Dynamic connector does: it can
	 * be dropped as a connector with two free ends. Other lines and connectors cannot.
	 */
	dynamicConnector?: boolean;
	/** The master's shapes drawn alone, for a preview; empty when they could not be resolved. */
	shapes: VisioShape[];
}
export interface VisioDocument {
	format: 'vsdx' | 'vsd' | 'vdx';
	/** The document stencil: visible masters in file order. Absent when the drawing has none. */
	masters?: VisioMaster[];
	/** File names of the stencils docked in the drawing window when it was saved (no folders). */
	stencils?: string[];
	/** Existing source FaceNames available for conservative source-backed font edits. */
	fontFamilies?: readonly string[];
	/** Saved external data (DataRecordSets): cached rows and shape links. Never refreshed here. */
	dataRecordsets?: VisioDataRecordset[];
	/** Stored Snap & Glue settings; `visioSnapGlue(document)` adds Visio's defaults. */
	snapGlue?: Partial<VisioSnapGlue>;
	/** What Protect Document covers; absent when nothing is protected. */
	protection?: VisioDocumentProtection;
	pages: VisioPage[];
	diagnostics: VisioDiagnostic[];
	/** Review comments (visio/comments.xml) and read-only Visio 2010 annotations. */
	comments?: VisioComment[];
	/**
	 * Visio's Check Diagram rule sets and the issues it last stored (visio/validation.xml). The
	 * rule formulas are kept as text; `checkVisioValidationRules` runs them.
	 */
	validation?: VisioValidation;
	/**
	 * The verified state of the digital signatures, set when the drawing is signed. An edit removes
	 * them, as Visio does, because a change invalidates them.
	 */
	signatures?: SignatureSummary;
	/**
	 * The drawing's VBA project, read-only; present when the package has macros. It is kept on
	 * save and never run; `readVisioVbaProject` gives its bytes and the `vbaProject` edit option
	 * replaces, adds or removes it.
	 */
	vba?: VbaDescriptor;
}
