import { lookupPresetShape } from '../../../geometry/preset-shape-evaluator';
import type { PptxElement } from '../../index';
import type { ToolContext, ToolResult } from '../types';
import { validateSlideIndex } from './helpers';

/** The adjust handles of an element's geometry, in the order the preset (or the file) lists them. */
export interface ShapeAdjustment {
	/** The guide name, such as `adj` or `adj2`. */
	name: string;
	/** The raw guide value (`a:gd`), the preset's default when the shape does not set it. */
	value: number;
}

type Adjustable = PptxElement & {
	shapeType?: string | undefined;
	shapeAdjustments?: Record<string, number> | undefined;
	customGeometryPaths?: readonly unknown[] | undefined;
};

export function shapeAdjustments(element: PptxElement): ShapeAdjustment[] {
	const { shapeType, shapeAdjustments: own = {}, customGeometryPaths } = element as Adjustable;
	const defaults =
		customGeometryPaths?.length || !shapeType ? own : (lookupPresetShape(shapeType)?.avLst ?? {});
	return Object.entries(defaults).map(([name, value]) => ({
		name,
		value: Object.hasOwn(own, name) ? (own[name] as number) : value,
	}));
}

/** Sets some adjustments and keeps the others. A name the geometry does not have is refused. */
export function applyShapeAdjustments(
	element: PptxElement,
	values: Readonly<Record<string, number>>,
): void {
	const current = shapeAdjustments(element);
	const names = new Set(current.map((entry) => entry.name));
	for (const [name, value] of Object.entries(values)) {
		// PowerPoint cannot open a file with a guide its preset does not define.
		if (!names.has(name))
			throw new Error(
				names.size > 0
					? `Unknown adjustment "${name}": this shape has ${[...names].join(', ')}.`
					: `Element '${element.id}' has no adjustments.`,
			);
		if (!Number.isFinite(value)) throw new Error(`Adjustment "${name}" must be a finite number.`);
	}
	(element as Adjustable).shapeAdjustments = {
		...(element as Adjustable).shapeAdjustments,
		...values,
	};
}

export interface SetShapeAdjustmentsParams {
	slideIndex: number;
	elementId: string;
	adjustments: Record<string, number>;
}

export function setShapeAdjustments(
	ctx: ToolContext,
	params: SetShapeAdjustmentsParams,
): ToolResult<{ elementId: string; adjustments: ShapeAdjustment[] }> {
	const err = validateSlideIndex(params.slideIndex, ctx.pptxData.slides.length);
	if (err) throw new Error(err);
	const element = ctx.pptxData.slides[params.slideIndex]?.elements.find(
		(candidate) => candidate.id === params.elementId,
	);
	if (!element)
		throw new Error(`Element '${params.elementId}' not found on slide ${params.slideIndex}.`);
	applyShapeAdjustments(element, params.adjustments);
	return {
		pptxData: ctx.pptxData,
		dirty: true,
		result: { elementId: params.elementId, adjustments: shapeAdjustments(element) },
	};
}
