import type { VisioDocument, VisioPage, VisioShape, VisioText, VisioTextRun } from '../model';
import type { VisioTextFormatEdit } from '../edit-formatting-commands';
import { visioShows } from '../visibility';
import { visioOwnPaint } from './own-paint';
import { hasLockedLayer, subShapeEntry, uniqueTopShape } from './page-shape-index';

/**
 * A top-level shape drawn here: no master, group, picture or layer. Stencil shapes take their
 * own paths: `visioStencilInstanceShape` for formatting and geometry, `visioStencilShape` for
 * whole-shape commands.
 */
export function visioLocalFormattingShape(
	page: VisioPage,
	shapeId: string,
): VisioShape | undefined {
	const shape = uniqueTopShape(page, shapeId);
	if (
		!shape ||
		shape.hidden ||
		shape.masterId ||
		shape.layerIds?.length ||
		shape.children.length ||
		(shape.kind !== 'shape' && shape.kind !== 'connector') ||
		shape.image ||
		shape.foreignVector
	)
		return undefined;
	return shape;
}
/** Whether the shape or any of its sub-shapes is a picture or foreign drawing. */
function holdsForeign(shape: VisioShape): boolean {
	const pending = [shape];
	for (let count = 0; pending.length && count < 10_000; ++count) {
		const node = pending.pop()!;
		if (node.image || node.foreignVector) return true;
		pending.push(...node.children);
	}
	return pending.length > 0;
}
/**
 * A shape dropped from a stencil (a master instance): one plain 2D shape, or a group whose
 * sub-shapes all come from the master. Its formatting, size and position are saved as local
 * values over the master. Stencil shapes sit on their stencil's layer, which only matters when
 * that layer is locked. Pictures, lines and connectors from a stencil are not edited yet.
 */
export function visioStencilInstanceShape(
	page: VisioPage,
	shapeId: string,
): VisioShape | undefined {
	const shape = uniqueTopShape(page, shapeId);
	if (
		!shape?.masterId ||
		!visioShows(shape) ||
		(shape.kind === 'group' ? !shape.children.length : shape.kind !== 'shape') ||
		(shape.kind === 'shape' && shape.children.length > 0) ||
		holdsForeign(shape) ||
		hasLockedLayer(page, shape)
	)
		return undefined;
	return shape;
}
/**
 * A sub-shape of a stencil group (Visio's sub-selection: a second click inside the selected
 * group). It takes fill, line and text formatting and text of its own; its size and place belong
 * to the group.
 */
export function visioStencilSubShape(page: VisioPage, shapeId: string): VisioShape | undefined {
	const found = subShapeEntry(page, shapeId);
	if (!found) return undefined;
	return visioStencilInstanceShape(page, found.top.id) &&
		visioShows(found.node) &&
		found.node.kind !== 'connector'
		? found.node
		: undefined;
}
/**
 * A shape a fill, line or text formatting command may target, sub-selected parts included, with the
 * paint of its own cells: a command changes those, whatever color its layer gives it.
 */
export function visioFormatTargetShape(page: VisioPage, shapeId: string): VisioShape | undefined {
	const shape = visioStyleFormattingShape(page, shapeId) ?? visioStencilSubShape(page, shapeId);
	return shape && visioOwnPaint(shape);
}
/**
 * A top-level shape dropped from a stencil that whole-shape commands (Duplicate, Copy, Group,
 * ordering) take as it is: a 2D shape or group that stays an instance of its master. Lines and
 * connectors from a stencil are left out, and so is a shape on a locked layer.
 */
export function visioStencilShape(
	page: VisioPage,
	shapeId: string,
	allowConnector = false,
): VisioShape | undefined {
	const shape = uniqueTopShape(page, shapeId);
	if (
		!shape?.masterId ||
		!visioShows(shape) ||
		(shape.kind !== 'shape' &&
			shape.kind !== 'group' &&
			!(allowConnector && shape.kind === 'connector')) ||
		shape.image ||
		shape.foreignVector ||
		hasLockedLayer(page, shape)
	)
		return undefined;
	return shape;
}
/** Scene-level candidate only; source formulas, rich markup and locks remain authoritative. */
export function visioStyleFormattingShape(
	page: VisioPage,
	shapeId: string,
): VisioShape | undefined {
	return visioLocalFormattingShape(page, shapeId) ?? visioStencilInstanceShape(page, shapeId);
}
/** Mixed runs can be formatted together; source row admission remains authoritative. */
export function visioFormattingShape(page: VisioPage, shapeId: string): VisioShape | undefined {
	return visioFormatTargetShape(page, shapeId);
}
/** Offer existing document fonts, avoiding invented font IDs or caches. */
export function visioFontFamilies(document: VisioDocument): readonly string[] {
	return [...new Set(document.fontFamilies ?? [])].sort((left, right) => left.localeCompare(right));
}

export interface VisioTextFormattingState {
	bold: boolean;
	italic: boolean;
	underline: boolean;
	strikethrough: boolean;
	bullets: boolean;
	fontFamily: string | undefined;
	fontSize: number | undefined;
	fontColor: string | undefined;
	horizontalAlign: VisioTextFormatEdit['horizontalAlign'];
	verticalAlign: VisioTextFormatEdit['verticalAlign'];
	canIndentDecrease: boolean;
}
/** Mixed selection styles toggle on unless every selected run already has that style. */
export function visioTextFormattingState(shapes: readonly VisioShape[]): VisioTextFormattingState {
	const common = <T>(values: readonly T[]): T | undefined =>
		values.length && values.every((value) => value === values[0]) ? values[0] : undefined;
	const runs = shapes.flatMap<VisioText | VisioTextRun>((shape) =>
		shape.text.runs.length ? shape.text.runs : [shape.text],
	);
	const styled = (key: 'bold' | 'italic' | 'underline' | 'strikethrough') =>
		!!runs.length && runs.every((run) => !!run[key]);
	const paragraphs = shapes.flatMap((shape) => shape.text.paragraphs ?? []);
	const alignment = common(
		shapes.flatMap((shape) =>
			shape.text.paragraphs?.length
				? shape.text.paragraphs.map((paragraph) => paragraph.horizontalAlign)
				: [shape.text.horizontalAlign],
		),
	);
	return {
		bold: styled('bold'),
		italic: styled('italic'),
		underline: styled('underline'),
		strikethrough: styled('strikethrough'),
		bullets:
			!!shapes.length &&
			shapes.every(
				(shape) =>
					!!shape.text.paragraphs?.length &&
					shape.text.paragraphs.every((paragraph) => !!paragraph.bullet),
			),
		fontFamily: common(runs.map((run) => run.fontFamily)),
		fontSize: common(runs.map((run) => run.fontSize)),
		fontColor: common(runs.map((run) => run.color)),
		horizontalAlign: alignment === 'distributed' ? undefined : alignment,
		verticalAlign: common(shapes.map((shape) => shape.text.verticalAlign)),
		canIndentDecrease: paragraphs.some((paragraph) => paragraph.indentLeft > 0),
	};
}

/** Ribbon indent increments use 18 physical points and do not follow page drawing scale. */
export function visioTextIndentCommand(
	page: VisioPage,
	shapeId: string,
	direction: 'increase' | 'decrease',
): VisioTextFormatEdit | undefined {
	const shape = visioFormattingShape(page, shapeId);
	const indentLeft = shape && visioTextIndentStep(shape, direction);
	return indentLeft === undefined
		? undefined
		: { type: 'format-text', pageId: page.id, shapeId, indentLeft };
}
/** The left indent one step on, in points, when the paragraphs share one. */
export function visioTextIndentStep(
	shape: VisioShape,
	direction: 'increase' | 'decrease',
): number | undefined {
	if (!['increase', 'decrease'].includes(direction)) return undefined;
	const paragraphs = shape.text.paragraphs ?? [];
	const left = paragraphs[0]?.indentLeft ?? 0;
	if (
		!Number.isFinite(left) ||
		left < 0 ||
		paragraphs.some((paragraph) => paragraph.indentLeft !== left)
	)
		return undefined;
	const points = left * 72;
	return Math.min(7200, Math.max(0, points + (direction === 'increase' ? 18 : -18)));
}

/** A size step requires a common rendered run size; absolute size changes admit mixed runs. */
export function visioTextFontStepCommand(
	page: VisioPage,
	shapeId: string,
	direction: 'increase' | 'decrease',
): VisioTextFormatEdit | undefined {
	const shape = visioFormattingShape(page, shapeId);
	const fontSize = shape && visioTextFontStep(shape, direction);
	return fontSize === undefined
		? undefined
		: { type: 'format-text', pageId: page.id, shapeId, fontSize };
}
/** The next font size, in points, when the runs share one. */
export function visioTextFontStep(
	shape: VisioShape,
	direction: 'increase' | 'decrease',
): number | undefined {
	if (!['increase', 'decrease'].includes(direction)) return undefined;
	const sizes = shape.text.runs.length
		? shape.text.runs.map((run) => run.fontSize)
		: [shape.text.fontSize];
	const size = sizes[0]!;
	if (!Number.isFinite(size) || sizes.some((value) => Math.abs(value - size) > 1e-10))
		return undefined;
	const current = size * 72;
	if (current < 1 || current > 1000) return undefined;
	const steps = [6, 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];
	return direction === 'increase'
		? (steps.find((value) => value > current + 0.001) ?? Math.min(1000, Math.ceil(current * 1.2)))
		: (steps.reverse().find((value) => value < current - 0.001) ??
				Math.max(1, Math.floor(current / 1.2)));
}
