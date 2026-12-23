// Drawing shapes in the editor: placing a drawn shape, and changing the selected one.
import { nextFloatHeight } from './print-float-locate';
import { defaultDrawingWrap } from './drawing-layout-default';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection, type EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	DEFAULT_DRAWN_SHAPE,
	drawingWrapOf,
	isDirectionalPreset,
	placementForWrap,
	type DrawingWrap,
	newShape,
	type PicturePlacement,
	type ShapeSpec,
} from 'ooxml-core/docx';
import { shapeOf } from 'ooxml-core/docx/ui';
import type { DrawingFill } from 'ooxml-core/drawingml';
import { schema } from './schema';
import {
	editSelectedMember,
	selectedGroupMember,
	type SelectedGroupMember,
} from './group-member-plugin';

export interface SelectedShape {
	pos: number;
	spec: ShapeSpec;
	widthPx: number;
	heightPx: number;
	anchored: boolean;
	placement: PicturePlacement | undefined;
	/** The member of the group selected on its own, which the commands below change instead. */
	member?: SelectedGroupMember;
}

const MIN_SIZE = 4;
const parse = <T>(value: unknown): T | undefined => {
	if (typeof value !== 'string') return undefined;
	try {
		return JSON.parse(value) as T;
	} catch {
		return undefined;
	}
};

/** The shape the selection is on (an image atom that carries a shape), if any. */
export function selectedShape(state: EditorState): SelectedShape | undefined {
	const { selection } = state;
	if (!(selection instanceof NodeSelection) || selection.node.type !== schema.nodes.image)
		return undefined;
	const spec = shapeOf(selection.node.attrs.shape);
	if (!spec) return undefined;
	const placement = parse<PicturePlacement>(selection.node.attrs.placement);
	const member = selectedGroupMember(state);
	return {
		...(member ? { member } : {}),
		pos: selection.from,
		spec,
		widthPx: Number(selection.node.attrs.widthPx),
		heightPx: Number(selection.node.attrs.heightPx),
		anchored: Boolean(selection.node.attrs.anchored),
		placement,
	};
}

/** The member's outline: a shape's line or a picture's border. */
const memberLine = ({ member }: SelectedGroupMember) =>
	member.shape?.line ?? member.picture?.outline;

const solid = (hex: string): DrawingFill => ({
	kind: 'solid',
	color: { kind: 'srgb', value: hex.replace('#', '').toUpperCase(), transforms: [] },
});

interface Change {
	spec?: ShapeSpec;
	widthPx?: number;
	heightPx?: number;
	anchored?: boolean;
	placement?: PicturePlacement | null;
	/** New text replaces the paragraphs read from the file, which are drawn over the shape. */
	text?: true;
}

function apply(view: EditorView, selected: SelectedShape, change: Change): boolean {
	const node = view.state.doc.nodeAt(selected.pos);
	if (!view.editable || !node || (!selected.spec.editable && change.anchored === undefined))
		return false;
	const attrs = {
		...node.attrs,
		...(change.spec ? { shape: JSON.stringify(change.spec) } : {}),
		...(change.widthPx !== undefined
			? { widthPx: Math.max(MIN_SIZE, Math.round(change.widthPx)) }
			: {}),
		...(change.heightPx !== undefined
			? { heightPx: Math.max(MIN_SIZE, Math.round(change.heightPx)) }
			: {}),
		...(change.anchored !== undefined ? { anchored: change.anchored } : {}),
		...(change.placement !== undefined
			? { placement: change.placement ? JSON.stringify(change.placement) : null }
			: {}),
		...(change.text ? { textBoxContent: null } : {}),
	};
	const tr = view.state.tr.setNodeMarkup(selected.pos, undefined, attrs);
	view.dispatch(closeHistory(tr.setSelection(NodeSelection.create(tr.doc, selected.pos))));
	return true;
}

/** Shape Fill: a `#rrggbb` colour, `none`, or `default` for the theme style's fill. */
export function setShapeFill(view: EditorView, value: string): boolean {
	const selected = selectedShape(view.state);
	if (!selected) return false;
	if (selected.member)
		return (
			Boolean(selected.member.member.shape) &&
			editSelectedMember(view, {
				fill: value === 'default' ? null : value === 'none' ? { kind: 'none' } : solid(value),
			})
		);
	const { fill: _old, ...rest } = selected.spec;
	const spec: ShapeSpec =
		value === 'default'
			? rest
			: { ...rest, fill: value === 'none' ? { kind: 'none' } : solid(value) };
	return apply(view, selected, { spec });
}

/** Shape Outline: a `#rrggbb` colour, `none`, or `default`. Keeps the weight and dash. */
export function setShapeOutline(view: EditorView, value: string): boolean {
	const selected = selectedShape(view.state);
	if (!selected) return false;
	const { line: old, ...rest } = selected.spec;
	const fill: DrawingFill | undefined =
		value === 'default' ? undefined : value === 'none' ? { kind: 'none' } : solid(value);
	if (selected.member) {
		const line = memberLine(selected.member);
		if (value === 'default' && !line?.widthEmu && !line?.dash)
			return editSelectedMember(view, { line: null });
		return editSelectedMember(view, { line: { ...line, ...(fill ? { fill } : {}) } });
	}
	if (value === 'default' && !old?.widthEmu && !old?.dash)
		return apply(view, selected, { spec: rest });
	return apply(view, selected, {
		spec: { ...rest, line: { ...old, ...(fill ? { fill } : {}) } },
	});
}

/** Shape Outline > Weight, in points. */
export function setShapeWeight(view: EditorView, points: number): boolean {
	const selected = selectedShape(view.state);
	if (!selected || !(points > 0)) return false;
	if (selected.member)
		return editSelectedMember(view, {
			line: { ...memberLine(selected.member), widthEmu: Math.round(points * 12700) },
		});
	const line = { ...selected.spec.line, widthEmu: Math.round(points * 12700) };
	return apply(view, selected, { spec: { ...selected.spec, line } });
}

export function setShapeText(view: EditorView, lines: string[]): boolean {
	const selected = selectedShape(view.state);
	if (selected?.member)
		return Boolean(selected.member.member.shape) && editSelectedMember(view, { text: lines });
	if (!selected?.spec.textEditable) return false;
	const { text: _old, ...rest } = selected.spec;
	return apply(view, selected, {
		spec: lines.some(Boolean) ? { ...rest, text: lines } : rest,
		text: true,
	});
}

export function setShapeSize(view: EditorView, widthPx?: number, heightPx?: number): boolean {
	const selected = selectedShape(view.state);
	if (selected?.member) {
		const { box } = selected.member;
		return editSelectedMember(view, {
			box: { ...box, width: widthPx ?? box.width, height: heightPx ?? box.height },
		});
	}
	return selected
		? apply(view, selected, {
				...(widthPx !== undefined ? { widthPx } : {}),
				...(heightPx !== undefined ? { heightPx } : {}),
			})
		: false;
}

export type ShapeWrap = DrawingWrap;

/** Wrap Text: the wrapping of the shape, or In Line with Text. */
export function setShapeWrap(view: EditorView, wrap: ShapeWrap): boolean {
	const selected = selectedShape(view.state);
	if (!selected) return false;
	if (wrap === 'inline') return apply(view, selected, { anchored: false, placement: null });
	const placement = placementForWrap(selected.anchored ? selected.placement : undefined, wrap);
	return apply(view, selected, { anchored: true, placement });
}

/** The Wrap Text choice that describes the selected shape. */
export function shapeWrapOf(shape: SelectedShape): ShapeWrap {
	return drawingWrapOf(shape.anchored, shape.placement);
}

export interface DrawnRect {
	/** Offset from the left edge of the text column and the top of the paragraph, in CSS pixels. */
	x: number;
	y: number;
	widthPx: number;
	heightPx: number;
	flipH?: boolean;
	flipV?: boolean;
}

/**
 * Places a drawn shape as a floating shape in front of text, anchored to the paragraph holding
 * `pos`, and selects it. Returns whether a shape was inserted.
 */
export function insertDrawnShape(
	view: EditorView,
	preset: string,
	pos: number,
	rect: Partial<DrawnRect> & Pick<DrawnRect, 'x' | 'y'>,
): boolean {
	if (!view.editable) return false;
	const $pos = view.state.doc.resolve(Math.min(pos, view.state.doc.content.size));
	let depth = $pos.depth;
	while (depth > 0 && $pos.node(depth).type.name !== 'paragraph') depth--;
	if (depth === 0) return false;
	const insertAt = $pos.start(depth);
	const directional = isDirectionalPreset(preset);
	const widthPx = Math.max(MIN_SIZE, Math.round(rect.widthPx ?? DEFAULT_DRAWN_SHAPE.widthPx));
	const heightPx = Math.max(
		directional ? 1 : MIN_SIZE,
		Math.round(rect.heightPx ?? (directional ? 0 : DEFAULT_DRAWN_SHAPE.heightPx)),
	);
	const spec: ShapeSpec = {
		...newShape(preset),
		...(rect.flipH ? { flipH: true } : {}),
		...(rect.flipV ? { flipV: true } : {}),
	};
	const wrap = defaultDrawingWrap(view.dom.ownerDocument, 'shape') ?? 'front';
	const placement =
		wrap === 'inline'
			? undefined
			: placementForWrap(undefined, wrap, {
					offsetXPx: rect.x,
					offsetYPx: rect.y,
				});
	const node = schema.nodes.image!.create({
		unsupported: 'Shape',
		widthPx,
		heightPx,
		anchored: Boolean(placement),
		placement: placement
			? JSON.stringify({ ...placement, relativeHeight: nextFloatHeight(view.state.doc) })
			: null,
		shape: JSON.stringify(spec),
	});
	const tr = view.state.tr.insert(insertAt, node);
	view.dispatch(
		closeHistory(tr.setSelection(NodeSelection.create(tr.doc, insertAt))).scrollIntoView(),
	);
	return true;
}
