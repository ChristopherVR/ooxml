import { patchPictureEffects, type PictureEffectPatch } from '../../drawingml/picture-effects';
import { anchorToPixelBox, pixelSizeToExtent } from '../layout/anchors';
import { createGridMetrics } from '../layout/metrics';
import { turnedBox } from '../layout/turned-box';
import type { DrawingAnchor, DrawingObject } from '../model';
import { removeSlicers } from '../slicer/book';
import { buttonAssignment } from '../read/form-button';
import { drawingMacro, drawingWithMacro } from './drawing-macros';
import { canReplaceMacro } from './kept-macro';
import { type EditContext, sheetAt, sheetDrawingAt } from './context';
import {
	normalizeWordArtColor,
	normalizeWordArtGradient,
	wordArtPaintEquals,
	wordArtRgb,
	type WordArtText,
} from '../../drawingml/word-art';
import type { ShapeNode } from '../model-shapes';
import { drawingSchemeColors } from '../drawing-theme';
import { xlsxShapePaintKit } from '../layout/shape-paint-engine';
import { patchWordArtShape, wordArtBody, wordArtShape } from '../word-art';

function drawingAt(ctx: EditContext, s: number, index: number): DrawingObject {
	const drawing = sheetDrawingAt(ctx.workbook, s, index);
	if (!drawing) throw new RangeError(`No drawing at index ${index} on sheet ${s}`);
	return drawing;
}

export function checkAnchor(anchor: DrawingAnchor): void {
	const points = [anchor.from, ...(anchor.to ? [anchor.to] : [])];
	for (const p of points)
		if (
			![p.row, p.col, p.rowOffset, p.colOffset].every(Number.isFinite) ||
			p.row < 0 ||
			p.col < 0 ||
			p.rowOffset < 0 ||
			p.colOffset < 0
		)
			throw new RangeError('A drawing anchor needs non-negative cell positions and offsets.');
	if (anchor.ext && !(anchor.ext.cx >= 0 && anchor.ext.cy >= 0))
		throw new RangeError('A drawing extent cannot be negative.');
}

function normalizeWordArt(value: WordArtText): WordArtText {
	const text = value.text.trim();
	const fill = wordArtRgb(value.style.fill);
	const outline = wordArtRgb(value.style.outline);
	const shadow = wordArtRgb(value.style.shadow);
	const gradient = normalizeWordArtGradient(value.style.gradient);
	const fillColor = gradient ? undefined : normalizeWordArtColor(value.style.fillColor);
	if (
		!text ||
		!fill ||
		(!gradient && value.style.fillColor !== undefined && !fillColor) ||
		(value.style.gradient !== undefined && !gradient) ||
		(value.style.outline !== undefined && !outline) ||
		(value.style.shadow !== undefined && !shadow)
	) {
		throw new RangeError('WordArt requires text and valid colors.');
	}
	return {
		text,
		style: {
			fill,
			...(fillColor ? { fillColor } : {}),
			...(gradient ? { gradient } : {}),
			...(outline ? { outline } : {}),
			...(shadow ? { shadow } : {}),
			...(value.style.warp ? { warp: structuredClone(value.style.warp) } : {}),
		},
	};
}

/** Inserts native worksheet WordArt as one drawing edit. */
export function addWordArt(
	ctx: EditContext,
	s: number,
	anchor: DrawingAnchor,
	value: WordArtText,
): number {
	checkAnchor(anchor);
	const sheet = sheetAt(ctx.workbook, s);
	const shape = wordArtShape(normalizeWordArt(value), anchor);
	return ctx.run(
		'Insert WordArt',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			sheet.drawings.push({
				kind: 'unsupported',
				description: 'text box',
				anchor: structuredClone(anchor),
				shape,
			});
			return sheet.drawings.length - 1;
		},
		{ sheet: s },
	);
}

/** WordArt made in Excel is changed in its markup, where only what is different is written. */
export function editOfficeWordArt(
	ctx: EditContext,
	s: number,
	drawing: Extract<DrawingObject, { kind: 'unsupported' }>,
	shape: ShapeNode,
	value: WordArtText,
): void {
	const source = drawing.sourceXml ?? shape.sourceShapeXml;
	const colors = drawingSchemeColors(ctx.workbook.theme);
	const theme = { scheme: (name: string) => colors[name] };
	const patched = source && xlsxShapePaintKit().patchOfficeWordArt(source, shape, value, theme);
	if (!patched) return;
	ctx.run(
		'Edit WordArt',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			drawing.shape = patched.shape;
			if (drawing.sourceXml) drawing.sourceXml = patched.xml;
			else patched.shape.sourceShapeXml = patched.xml;
		},
		{ sheet: s },
	);
}

export function editWordArt(ctx: EditContext, s: number, index: number, value: WordArtText): void {
	const drawing = drawingAt(ctx, s, index);
	if (drawing.kind !== 'unsupported' || !drawing.shape?.wordArt) return;
	const next = normalizeWordArt(value);
	const shape = drawing.shape;
	if (shape.officeWordArt) {
		const { glow, reflection } = value.style;
		return editOfficeWordArt(ctx, s, drawing, shape, {
			text: value.text === shape.text?.text ? value.text : next.text,
			style: { ...next.style, ...(glow && { glow }), ...(reflection && { reflection }) },
		});
	}
	if (shape.text?.text === value.text) next.text = value.text;
	if (
		shape.text?.text === next.text &&
		shape.wordArt &&
		wordArtPaintEquals(shape.wordArt, next.style) &&
		JSON.stringify(shape.wordArt.warp) === JSON.stringify(next.style.warp)
	)
		return;
	ctx.run(
		'Edit WordArt',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			drawing.shape = { ...shape, wordArt: next.style, text: wordArtBody(next, shape.text) };
			if (drawing.sourceXml) drawing.wordArtEdited = true;
			else if (shape.sourceShapeXml)
				drawing.shape.sourceShapeXml = patchWordArtShape(shape.sourceShapeXml, drawing.shape);
		},
		{ sheet: s },
	);
}

/**
 * Moves or resizes a picture, chart or shape (one undo step). The saved drawing part is
 * regenerated from the model, so the new anchor is what Excel shows. The anchor of a turned shape
 * has the sides it seems to have (`layout/turned-box.ts`).
 */
export function setDrawingAnchor(
	ctx: EditContext,
	s: number,
	index: number,
	anchor: DrawingAnchor,
): void {
	const drawing = drawingAt(ctx, s, index);
	checkAnchor(anchor);
	const shape = drawing.kind === 'unsupported' ? drawing.shape : undefined;
	const sheet = sheetAt(ctx.workbook, s);
	const extent = drawing.kind === 'image' || shape ? resizedExtent() : undefined;
	ctx.run(
		'Move object',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			drawing.anchor = structuredClone(anchor);
			if (drawing.kind === 'formControl') {
				delete drawing.legacyAnchor;
				drawing.moved = true;
			}
			if (extent) {
				if (drawing.kind === 'image') drawing.resized = extent;
				if (drawing.kind === 'unsupported' && shape) {
					shape.frame = { ...shape.frame, width: extent.cx, height: extent.cy };
					if (drawing.sourceXml) drawing.shapeEdit = { ...drawing.shapeEdit, extent: true };
				}
			}
		},
		{ sheet: s },
	);

	function resizedExtent() {
		const metrics = createGridMetrics(sheet, { zoom: 100 });
		const before = anchorToPixelBox(sheet, drawing.anchor, metrics);
		const after = anchorToPixelBox(sheet, anchor, metrics);
		if (before.w === after.w && before.h === after.h) return undefined;
		const own = turnedBox(after, shape?.rotation);
		return pixelSizeToExtent(own.w, own.h);
	}
}

export function assignDrawingMacro(
	ctx: EditContext,
	s: number,
	index: number,
	name: string | null,
): void {
	const drawing = drawingAt(ctx, s, index);
	if (drawing.kind === 'formControl') return assignButtonMacro(ctx, s, index, name);
	if (drawingMacro(drawing) === (name ?? '')) return;
	const next = drawingWithMacro(drawing, name);
	const sheet = sheetAt(ctx.workbook, s);
	ctx.run(
		'Assign Macro',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			sheet.drawings[index] = next;
		},
		{ sheet: s },
	);
}

export function assignButtonMacro(
	ctx: EditContext,
	s: number,
	index: number,
	name: string | null,
): void {
	const button = drawingAt(ctx, s, index);
	const sheet = sheetAt(ctx.workbook, s);
	if (
		button.kind !== 'formControl' ||
		button.controlType !== 'button' ||
		button.activeX ||
		(button.assignedMacro === null && !canReplaceMacro(button)) ||
		(name !== null && buttonAssignment(name) !== name) ||
		sheet.drawings.some(
			(item) => item !== button && item.kind === 'formControl' && item.shapeId === button.shapeId,
		)
	)
		throw new Error('The macro assigned to this button is unavailable.');
	if (button.assignedMacro === (name ?? undefined)) return;
	ctx.run(
		'Assign Macro',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			const next = { ...button, assignmentEdited: true as const };
			delete next.savedMacro;
			if (name === null) delete next.assignedMacro;
			else next.assignedMacro = name;
			sheet.drawings[index] = next;
		},
		{ sheet: s },
	);
}

/** Deletes a picture, chart or shape (one undo step). */
export function deleteDrawing(ctx: EditContext, s: number, index: number): void {
	const doomed = drawingAt(ctx, s, index);
	const sheet = sheetAt(ctx.workbook, s);
	if (doomed.kind === 'slicer') {
		ctx.run(
			'Delete slicer',
			'annotations',
			[{ kind: 'workbook' }],
			() => removeSlicers(ctx.workbook, (slicer) => slicer.name === doomed.name),
			{ sheet: s },
		);
		return;
	}
	ctx.run(
		'Delete object',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			sheet.drawings.splice(index, 1);
		},
		{ sheet: s },
	);
}

/** Crops the picture in source-image fractions (one undo step). Negative insets pad the frame. */
export function setPictureCrop(
	ctx: EditContext,
	s: number,
	index: number,
	crop: import('../../drawingml/picture-crop').DrawingPictureCrop,
): void {
	const drawing = drawingAt(ctx, s, index);
	if (drawing.kind !== 'image') throw new RangeError('Only pictures can be cropped');
	const sides = ['cropLeft', 'cropTop', 'cropRight', 'cropBottom'] as const;
	if (
		sides.some((side) => crop[side] !== undefined && !Number.isFinite(crop[side])) ||
		1 - (crop.cropLeft ?? 0) - (crop.cropRight ?? 0) <= 0 ||
		1 - (crop.cropTop ?? 0) - (crop.cropBottom ?? 0) <= 0
	)
		throw new RangeError('Picture crop needs a positive source span and finite insets');
	ctx.run(
		'Crop picture',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			drawing.crop = Object.fromEntries(
				sides.flatMap((side) => (crop[side] === undefined ? [] : [[side, crop[side]]])),
			);
		},
		{ sheet: s },
	);
}

/** Applies admitted picture effects in one undo step, retaining every unknown effect. */
export function editPictureEffects(
	ctx: EditContext,
	s: number,
	index: number,
	patch: PictureEffectPatch,
): void {
	const drawing = drawingAt(ctx, s, index);
	if (drawing.kind !== 'image') throw new RangeError('Only pictures have picture effects');
	const effects = patchPictureEffects(drawing.effects ?? [], patch);
	ctx.run(
		'Format picture',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			drawing.effects = effects;
		},
		{ sheet: s },
	);
}
