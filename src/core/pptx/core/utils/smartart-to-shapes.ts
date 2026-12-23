/**
 * SmartArt Design > Convert to Shapes: a diagram as ordinary slide objects that look as it did.
 *
 * A diagram's label has a rectangle and a turn of its own (`dsp:txXfrm`); an ordinary shape's words
 * lie in its text area and turn with it. Where insets put them in the same place the shape keeps
 * them; otherwise they become a text box of their own over the shape, which every renderer and
 * PowerPoint draw alike.
 *
 * @module smartart-to-shapes
 */
import { normalTurn, turnedAbout } from '../../../geometry/turned-rect';
import type {
	PptxElement,
	PptxSmartArtData,
	ShapePptxElement,
	ShapeStyle,
	TextPptxElement,
	TextStyle,
} from '../types';
import { decomposeSmartArt } from './smartart-decompose';
import type { DrawingBounds } from './smartart-decompose-dispatch';
import { smartArtElementTextFrame, type LabelFrame } from './smartart-element-style-label';
import { nextId } from './smartart-helpers';
import { textFrameEdges } from './smartart-text-frame-insets';

/** How far (pixels) a label may reach past the shape's text area and still be kept in the shape. */
const EDGE_SLACK = 2;
/** Turns (degrees) closer than this are the same turn. */
const TURN_SLACK = 0.5;

const UNPAINTED: ShapeStyle = {
	fillMode: 'none',
	fillColor: 'transparent',
	strokeColor: 'transparent',
	strokeWidth: 0,
};

/** The fill and outline a slide shape has: a diagram's `none` is not a colour one can carry. */
function slidePaint(style: ShapeStyle | undefined): ShapeStyle {
	const { fillMode, fillColor, strokeColor, strokeWidth } = UNPAINTED;
	const outline = style?.strokeColor;
	return {
		...style,
		...(style?.fillColor === 'none' && { fillMode, fillColor }),
		// Without an outline of its own the shape got a lighter shade of its fill: none has no shade.
		...((outline === undefined || outline === 'none' || outline.includes('NaN')) && {
			strokeColor,
			strokeWidth,
		}),
	};
}

const isUnpainted = (style: ShapeStyle | undefined): boolean =>
	style?.fillMode === 'none' && !style.strokeWidth;

/** The insets that place `frame` in `shape`, or `undefined` when none do. */
function insetsInShape(shape: ShapePptxElement, frame: LabelFrame): TextStyle | undefined {
	const turn = shape.rotation ?? 0;
	const own = normalTurn((frame.rotation ?? 0) - turn);
	if (Math.min(own, 360 - own) > TURN_SLACK) return undefined;
	const edges = textFrameEdges(shape, turnedAbout(frame, shape, -turn));
	if (Object.values(edges).some((edge) => edge < -EDGE_SLACK)) return undefined;
	const inset = (edge: number, inside = 0): number => Math.max(0, Math.round(edge + inside));
	return {
		bodyInsetLeft: inset(edges.left, frame.insets?.left),
		bodyInsetTop: inset(edges.top, frame.insets?.top),
		bodyInsetRight: inset(edges.right, frame.insets?.right),
		bodyInsetBottom: inset(edges.bottom, frame.insets?.bottom),
	};
}

/** The words of `shape` as a text box in their own rectangle, turned as they were. */
function textBox(shape: ShapePptxElement, frame: LabelFrame): TextPptxElement {
	return {
		id: nextId('sa-label'),
		type: 'text',
		x: Math.round(frame.x),
		y: Math.round(frame.y),
		width: Math.max(1, Math.round(frame.width)),
		height: Math.max(1, Math.round(frame.height)),
		...(frame.rotation && { rotation: frame.rotation }),
		shapeStyle: { ...UNPAINTED },
		text: shape.text,
		textSegments: shape.textSegments,
		textStyle: {
			...shape.textStyle,
			bodyInsetLeft: frame.insets?.left ?? 0,
			bodyInsetTop: frame.insets?.top ?? 0,
			bodyInsetRight: frame.insets?.right ?? 0,
			bodyInsetBottom: frame.insets?.bottom ?? 0,
		},
	};
}

function slideObjects(element: PptxElement): PptxElement[] {
	if (element.type !== 'shape') return [element];
	const shape: ShapePptxElement = { ...element, shapeStyle: slidePaint(element.shapeStyle) };
	if (!shape.text?.trim()) return [shape];
	const frame = smartArtElementTextFrame(element);
	if (!frame) {
		// Words without a frame of their own are drawn upright in a turned shape.
		if (normalTurn(shape.rotation ?? 0) === 0) return [shape];
		return [{ ...shape, textStyle: { ...shape.textStyle, upright: true } }];
	}
	const insets = insetsInShape(shape, frame);
	if (insets) return [{ ...shape, textStyle: { ...shape.textStyle, ...insets } }];
	const label = textBox(shape, frame);
	if (isUnpainted(shape.shapeStyle)) return [label];
	const bare = { ...shape, text: '', textSegments: [{ text: '', style: shape.textStyle ?? {} }] };
	return [bare, label];
}

/**
 * The diagram as slide objects in drawing order, or `undefined` when it cannot be laid out.
 * `containerBounds` is the SmartArt's box on the slide.
 */
export function convertSmartArtToShapes(
	smartArtData: PptxSmartArtData,
	containerBounds: DrawingBounds,
	themeColorMap?: Record<string, string>,
): PptxElement[] | undefined {
	return decomposeSmartArt(smartArtData, containerBounds, themeColorMap)?.flatMap(slideObjects);
}
