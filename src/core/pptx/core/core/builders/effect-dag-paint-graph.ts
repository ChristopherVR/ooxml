/**
 * The steps of the shared effect graph (`drawingml/effect-dag-graph.ts`) as the few image
 * operations a PowerPoint painter runs ({@link EffectGraphStep}), with the colours resolved
 * against the slide's theme and the lengths in pixels. Every colour operation is one colour
 * matrix; a shadow or a glow is its colour, moved, grown and blurred with the profiles of
 * `effect-profile.ts`.
 */
import type {
	DrawingEffectGraph,
	DrawingEffectGraphNode,
} from '../../../../drawingml/effect-dag-graph';
import type { DrawingDagColorOp } from '../../../../drawingml/effect-dag-model';
import {
	GLOW_GROW_FRACTION,
	GLOW_SIGMA_FRACTION,
	SHADOW_BLUR_TO_CSS,
	SOFT_EDGE_BLUR_FACTOR,
	SOFT_EDGE_ERODE_FACTOR,
} from '../../../editor/render/effect-profile';
import { OBJECT_DRAWING_VIEW } from '../../color/object-drawing-view';
import type { EffectGraphStep, EffectPaintGraph, ShapeStyle, XmlObject } from '../../types';
import {
	alphaOnly,
	blackOrWhite,
	channels,
	hueTurn,
	inColor,
	type Matrix,
	ramp,
	rgbOf,
	saturation,
	sepia,
	STEEP,
	UNCHANGED,
} from './effect-color-matrix';
import { extractDagDuotone } from './effect-dag-specific-helpers';

export interface EffectPaintGraphContext {
	emuPerPx: number;
	parseColor: (colorNode: XmlObject | undefined, placeholderColor?: string) => string | undefined;
	extractColorOpacity: (colorNode: XmlObject | undefined) => number | undefined;
	ensureArray: (value: unknown) => XmlObject[];
	/** The node an `a:fillOverlay` takes its one colour from. */
	overlayColorHost: (fillOverlay: XmlObject) => XmlObject | undefined;
}

/** A grown silhouette is some forty primitives of a filter, so few of them are allowed. */
const MAX_GLOWS = 4;

/** The painter's graph, or `undefined` when it would be too much to paint for one shape. */
export function buildEffectPaintGraph(
	graph: DrawingEffectGraph<XmlObject>,
	context: EffectPaintGraphContext,
): { graph: EffectPaintGraph; approximations: string[] } | undefined {
	const steps: EffectGraphStep[] = [];
	const approximations = new Set(graph.approximations);
	/** The painter's step for each step of the shared graph. */
	const placed: number[] = [];
	const at = (index: number) => placed[index] ?? 0;
	const add = (step: EffectGraphStep) => steps.push(step) - 1;
	const matrices = (input: number, list: Matrix[]) =>
		list
			.map((values) => values.map(round))
			.filter((values) => String(values) !== UNCHANGED)
			.reduce((from, values) => add({ kind: 'matrix', input: from, values }), input);
	const px = (emu: number | undefined) => Math.max(0, emu ?? 0) / context.emuPerPx;
	/** The matrix of a layer in the colour that `node` holds; without a colour it is not seen. */
	const layerColor = (node: XmlObject | undefined, inverse = false): Matrix => {
		const rgb = node && rgbOf(context.parseColor(node));
		const opacity = rgb ? clampUnit(context.extractColorOpacity(node) ?? 1) : 0;
		return inverse
			? inColor(rgb ?? [0, 0, 0], -opacity, opacity)
			: inColor(rgb ?? [0, 0, 0], opacity);
	};

	const effect = (node: Extract<DrawingEffectGraphNode<XmlObject>, { kind: 'effect' }>) => {
		const input = at(node.input);
		const own = node.effect;
		switch (own.kind) {
			case 'outerShadow':
			case 'innerShadow': {
				const inner = own.kind === 'innerShadow';
				const angle = (((own.directionAngle ?? 0) / 60000) * Math.PI) / 180;
				// An inner shadow lies on the edge its offset points to: the outside moves the other way.
				const distance = px(own.distanceEmu) * (inner ? -1 : 1);
				const moved = add({
					kind: 'offset',
					input: matrices(input, [layerColor(node.source, inner)]),
					x: round(Math.cos(angle) * distance),
					y: round(Math.sin(angle) * distance),
					...(own.kind === 'outerShadow' && own.rotateWithShape === false && { onSlide: true }),
				});
				const deviation = (px(own.blurRadiusEmu) * SHADOW_BLUR_TO_CSS) / 2;
				const soft = add({ kind: 'blur', input: moved, deviation: round(deviation) });
				return inner ? add({ kind: 'mask', input: soft, mask: input }) : soft;
			}
			case 'glow': {
				const radius = px(own.radiusEmu);
				// Coloured after it is grown: growing lays copies over each other, which adds alpha up.
				const grown = add({ kind: 'grow', input, radius: round(radius * GLOW_GROW_FRACTION) });
				return add({
					kind: 'blur',
					input: matrices(grown, [layerColor(node.source)]),
					deviation: round(radius * GLOW_SIGMA_FRACTION),
				});
			}
			case 'softEdge': {
				const radius = px(own.radiusEmu);
				const eroded = add({
					kind: 'grow',
					input,
					radius: -round(radius * SOFT_EDGE_ERODE_FACTOR),
				});
				const deviation = round(radius * SOFT_EDGE_BLUR_FACTOR);
				return add({ kind: 'mask', input, mask: add({ kind: 'blur', input: eroded, deviation }) });
			}
			case 'blur':
				return add({ kind: 'blur', input, deviation: round(px(own.radiusEmu)) });
			case 'fillOverlay': {
				const host = node.source && context.overlayColorHost(node.source);
				if (!node.source || !OBJECT_DRAWING_VIEW.child(node.source, 'solidFill'))
					approximations.add(host ? 'fillOverlay in one colour' : 'fillOverlay not applied');
				return matrices(input, [layerColor(host)]);
			}
			default:
				return input;
		}
	};

	const colorOp = (input: number, op: DrawingDagColorOp<XmlObject>): number => {
		const missing = () => {
			approximations.add(`${op.kind} not applied`);
			return input;
		};
		switch (op.kind) {
			case 'grayscale':
				return matrices(input, [saturation(0)]);
			case 'biLevel':
				return matrices(input, [blackOrWhite(op.threshold)]);
			case 'luminance': {
				const contrast = Math.max(0, 1 + op.contrast);
				return matrices(input, [
					channels(Math.max(0, 1 + op.brightness)),
					channels(contrast, 0.5 - 0.5 * contrast),
				]);
			}
			case 'hsl':
				return matrices(input, [
					hueTurn(op.hue),
					saturation(Math.max(0, 1 + op.saturation)),
					channels(Math.max(0, 1 + op.luminance)),
				]);
			case 'tint':
				return matrices(input, [sepia(op.amount), hueTurn(op.hue)]);
			case 'duotone': {
				const style: Partial<ShapeStyle> = {};
				if (op.source) extractDagDuotone({ 'a:duotone': op.source }, style, context);
				const from = rgbOf(style.dagDuotone?.color1);
				const to = rgbOf(style.dagDuotone?.color2);
				return from && to ? matrices(input, [ramp(from, to)]) : missing();
			}
			case 'colorReplace': {
				const rgb = rgbOf(context.parseColor(op.source));
				return rgb ? matrices(input, [inColor(rgb, 1)]) : missing();
			}
			case 'alphaBiLevel':
				// Never at zero, which would fill the surroundings of the shape.
				return matrices(input, [alphaOnly(STEEP, 1 - STEEP * Math.max(op.threshold, 2 / STEEP))]);
			case 'alphaCeiling':
				return matrices(input, [alphaOnly(STEEP)]);
			case 'alphaFloor':
				return matrices(input, [alphaOnly(STEEP, 1 - STEEP)]);
			default:
				return missing();
		}
	};

	for (const node of graph.nodes) {
		switch (node.kind) {
			case 'source':
				placed.push(add({ kind: 'source' }));
				break;
			case 'effect':
				placed.push(effect(node));
				break;
			case 'colorOp':
				placed.push(colorOp(at(node.input), node.op));
				break;
			case 'alpha':
				placed.push(matrices(at(node.input), [alphaOnly(Math.max(0, node.amount))]));
				break;
			case 'alphaMask':
				placed.push(add({ kind: 'mask', input: at(node.input), mask: at(node.mask) }));
				break;
			case 'fill':
				placed.push(
					matrices(at(node.input), [
						layerColor(node.source && OBJECT_DRAWING_VIEW.child(node.source, 'solidFill')),
					]),
				);
				break;
			case 'offset':
				placed.push(
					add({
						kind: 'offset',
						input: at(node.input),
						x: round(node.xEmu / context.emuPerPx),
						y: round(node.yEmu / context.emuPerPx),
						...((node.relativeX !== 0 || node.relativeY !== 0) && {
							relativeX: round(node.relativeX),
							relativeY: round(node.relativeY),
						}),
					}),
				);
				break;
			case 'composite':
				placed.push(
					add({
						kind: 'composite',
						layers: node.layers.map(({ image, blend }) =>
							blend === 'over' ? { image: at(image) } : { image: at(image), blend },
						),
					}),
				);
				break;
		}
	}
	const glows = steps.filter((step) => step.kind === 'grow' && step.radius > 0).length;
	return glows > MAX_GLOWS
		? undefined
		: {
				graph: { steps, output: at(graph.output) },
				approximations: [...approximations],
			};
}

function clampUnit(value: number): number {
	return Math.min(1, Math.max(0, value));
}

function round(value: number): number {
	return Number.isFinite(value) ? Math.round(value * 1e4) / 1e4 + 0 : 0;
}
