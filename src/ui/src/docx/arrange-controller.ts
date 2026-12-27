import {
	alignDrawingBox,
	alignDrawingToPage,
	distributeDrawingBoxes,
	drawingBounds,
	drawingMovement,
	drawingPosition,
	drawingStackOrder,
	drawingWrapOf,
	placeDrawingBox,
	rotateDrawing,
	groupMemberTransform,
	setDrawingWrap,
	type DrawingAlignment,
	type DrawingAlignTarget,
	type DrawingPosition,
	type DrawingTransform,
	type InlineImage,
	type PicturePlacement,
} from 'ooxml-core/docx';
import { drawingField, textBoxOf, wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { drawingGeometry } from './arrange-geometry';
import { storyDrawings, toggleArrangePane } from './arrange-pane';
import { altTextDialog, arrangementDialog } from './arrange-dialog';
import { groupSelectedShapes } from './arrange-group';
import { describedDrawing, drawingPositions, takesDecorativeMark } from './arrange-selection';
import { isDrawingWrap, saveDrawingWrap } from './drawing-layout-default';
import type { EditorCore } from './editor-core';
import { focusView } from './focus-view';
import { editSelectedMember, selectedGroupMember } from './group-member-plugin';
import { isNoteStory } from './note-story';
import { floatOrigin } from './picture-format-commands';
import { parsePlacement, shapeSpecOf } from './print-float-locate';
import { tablePropertiesContext } from './table-properties';

const targets = new WeakMap<EditorView, DrawingAlignTarget>();
const alignments: readonly DrawingAlignment[] = [
	'left',
	'center',
	'right',
	'top',
	'middle',
	'bottom',
];

function isAlignment(value: string): value is DrawingAlignment {
	return alignments.some((alignment) => alignment === value);
}

export function drawingImage(node: ProseMirrorNode | null): InlineImage | undefined {
	if (!node || node.type.name !== 'image') return undefined;
	const placement = parsePlacement(node.attrs.placement);
	return {
		relId: String(node.attrs.relId),
		partName: String(node.attrs.partName),
		contentType: String(node.attrs.contentType),
		widthPx: Number(node.attrs.widthPx),
		heightPx: Number(node.attrs.heightPx),
		anchored: Boolean(node.attrs.anchored),
		...(placement ? { placement } : {}),
	};
}

function applyPlacement(tr: Transaction, pos: number, placement: PicturePlacement | undefined) {
	const node = tr.doc.nodeAt(pos);
	if (!node) return;
	const anchored = Boolean(placement);
	const serialized = placement ? JSON.stringify(placement) : null;
	if (Boolean(node.attrs.anchored) !== anchored) tr.setNodeAttribute(pos, 'anchored', anchored);
	if (node.attrs.placement !== serialized) tr.setNodeAttribute(pos, 'placement', serialized);
}

function commit(view: EditorView, tr: Transaction) {
	if (!tr.docChanged) return;
	const { selection } = view.state;
	if (
		selection instanceof NodeSelection &&
		tr.doc.nodeAt(selection.from)?.type.name === 'image' &&
		!tr.selectionSet
	) {
		tr.setSelection(
			tr.selection instanceof NodeSelection
				? tr.selection
				: NodeSelection.create(tr.doc, selection.from),
		);
	}
	const history = wordYjsPluginKey.getState(view.state);
	history?.stopCapturing();
	view.dispatch(closeHistory(tr));
	history?.stopCapturing();
}

function align(
	core: EditorCore,
	view: EditorView,
	tr: Transaction,
	positions: readonly number[],
	value: string,
) {
	if (value === 'page' || value === 'margin' || value === 'selected') {
		if (value !== 'selected' || positions.length >= 2) targets.set(view, value);
		return;
	}
	const preferred = targets.get(view);
	const target =
		positions.length === 1 && preferred === 'selected'
			? 'margin'
			: (preferred ?? (positions.length > 1 ? 'selected' : 'margin'));
	const drawings = positions.map((pos) => ({
		pos,
		placement: drawingImage(view.state.doc.nodeAt(pos))?.placement,
	}));
	if (!drawings.every((drawing) => drawing.placement)) return;
	if (target !== 'selected' && isAlignment(value)) {
		for (const { pos, placement } of drawings)
			if (placement) applyPlacement(tr, pos, alignDrawingToPage(placement, target, value));
		return;
	}
	const items = drawings.flatMap(({ pos, placement }) => {
		const geometry = placement && drawingGeometry(core, view, pos);
		return placement && geometry ? [{ pos, placement, ...geometry }] : [];
	});
	const first = items[0];
	if (
		!first ||
		items.length !== positions.length ||
		items.some((item) => first.sheet !== item.sheet)
	)
		return;
	const boxes = items.map(({ box }) => box);
	const bounds =
		target === 'page' ? first.pageBox : target === 'margin' ? first.margins : drawingBounds(boxes);
	if (!bounds) return;
	const next =
		value === 'x' || value === 'y'
			? items.length >= 3
				? distributeDrawingBoxes(boxes, bounds, value)
				: []
			: isAlignment(value) && items.length >= 2
				? boxes.map((box) => alignDrawingBox(box, bounds, value))
				: [];
	next.forEach((box, i) => {
		const item = items[i];
		if (!item) return;
		const axis =
			value === 'x' || value === 'left' || value === 'center' || value === 'right' ? 'x' : 'y';
		if (box[axis] !== item.box[axis])
			applyPlacement(
				tr,
				item.pos,
				placeDrawingBox(item.placement, box, {
					[axis]: item.origins[axis],
				}),
			);
	});
}

function order(
	view: EditorView,
	tr: Transaction,
	pos: number,
	value: string,
	placement: PicturePlacement,
) {
	if (value !== 'forward' && value !== 'backward' && value !== 'first' && value !== 'last') return;
	const items = storyDrawings(view).filter(
		(item) =>
			view.state.doc.nodeAt(item.pos)?.attrs.anchored &&
			item.behind === Boolean(placement.behindText),
	);
	const next = drawingStackOrder(
		items.map(({ height }) => height),
		items.findIndex((item) => item.pos === pos),
		value,
	);
	next?.forEach((height, i) => {
		const item = items[i];
		if (!item) return;
		const old = parsePlacement(view.state.doc.nodeAt(item.pos)?.attrs.placement);
		if (old && old.relativeHeight !== height)
			applyPlacement(tr, item.pos, { ...old, relativeHeight: height });
	});
}

function direction(
	view: EditorView,
	tr: Transaction,
	node: ProseMirrorNode | null,
	pos: number,
	value: string,
) {
	if (value !== 'horizontal' && value !== 'clockwise' && value !== 'counterclockwise') return;
	if (node?.attrs.textBoxContent) {
		const before = textBoxOf(node.attrs.textBoxContent);
		if (!before) return;
		const { vertical: _old, ...content } = before;
		const vertical =
			value === 'clockwise' ? 'vert' : value === 'counterclockwise' ? 'vert270' : undefined;
		tr.setNodeAttribute(
			pos,
			'textBoxContent',
			JSON.stringify({ ...content, ...(vertical ? { vertical } : {}) }),
		);
		return;
	}
	const textDirection =
		value === 'clockwise' ? 'tbRl' : value === 'counterclockwise' ? 'btLr' : 'lrTb';
	for (const cell of tablePropertiesContext(view.state)?.cells ?? [])
		tr.setNodeAttribute(cell.pos, 'textDirection', textDirection);
}

function rotate(
	view: EditorView,
	pos: number,
	node: ProseMirrorNode,
	value: 'left' | 'right' | 'flipH' | 'flipV' | number,
) {
	const member = selectedGroupMember(view.state);
	if (member?.pos === pos) {
		editSelectedMember(view, {
			transform: rotateDrawing(groupMemberTransform(member.member), value),
		});
		return;
	}
	const shape = shapeSpecOf(node);
	const transform: DrawingTransform = shape ?? drawingField(node.attrs, 'transform') ?? {};
	const next = rotateDrawing(transform, value);
	commit(
		view,
		view.state.tr.setNodeAttribute(pos, shape ? 'shape' : 'transform', JSON.stringify(next)),
	);
}

/** The Alt Text dialog of the selected picture, shape, chart, SmartArt graphic or other object. */
function openAltText(core: EditorCore, view: EditorView): void {
	const node = describedDrawing(view.state.selection);
	if (!node) return;
	const pos = view.state.selection.from;
	const before = String(node.attrs.altText ?? '');
	const marked = Boolean(node.attrs.decorative);
	altTextDialog(
		core,
		view,
		pos,
		before,
		takesDecorativeMark(node) ? marked : undefined,
		(text, decorative) => {
			const tr = view.state.tr;
			if (text !== before) tr.setNodeAttribute(pos, 'altText', text || null);
			if (decorative !== marked) tr.setNodeAttribute(pos, 'decorative', decorative || null);
			if (tr.docChanged) commit(view, tr);
		},
	);
}

/** Edit Wrap Points: any other wrapping than Tight or Through becomes Tight first, as in Word. */
function editWrapPoints(
	core: EditorCore,
	view: EditorView,
	tr: Transaction,
	pos: number,
	image: InlineImage,
): void {
	if (image.placement?.wrap !== 'tight' && image.placement?.wrap !== 'through')
		applyPlacement(tr, pos, setDrawingWrap(image, 'tight').placement);
	commit(view, tr);
	const { doc } = view.state;
	void import('./drawing-overlays').then(({ startWrapPoints }) => {
		if (view.isDestroyed || view.state.doc !== doc) return;
		startWrapPoints({
			view,
			pos,
			pages:
				core.pages.viewMode === 'print' && view === core.view
					? core.shell.printLayout?.element
					: undefined,
			canvas: core.shell.canvas,
			locale: core.locale,
			protection: core.model.protection,
			change(at, placement) {
				const change = view.state.tr;
				applyPlacement(change, at, placement);
				commit(view, change);
			},
		});
	}, core.host.reportError);
}

export function runArrange(
	core: EditorCore,
	view: EditorView,
	action: { key: string; value: string },
): void {
	const { key, value } = action;
	if (key === 'pane') return toggleArrangePane(core, view);
	if (!view.editable || core.readOnly) return;
	if (
		core.pages.viewMode !== 'print' &&
		(key === 'align' ||
			key === 'group' ||
			(key === 'wrap' && (value === 'move' || value === 'fix')))
	)
		return;
	if (key === 'alt') return openAltText(core, view);
	const { selection, doc } = view.state;
	const positions = drawingPositions(view.state);
	const pos = selection.from;
	const node = positions.length ? doc.nodeAt(pos) : null;
	const tr = view.state.tr;
	if (key === 'direction') {
		direction(view, tr, node, pos, value);
		commit(view, tr);
		focusView(view);
		return;
	}
	const image = drawingImage(node);
	if (!node || !image) return;
	if (node.attrs.vmlFloat && ((!node.attrs.vmlPicture && key === 'rotate') || value === 'inline'))
		return;
	// The positions and wrapping styles that would make a note's drawing float.
	if (
		(key === 'wrap' || key === 'position' || key === 'order') &&
		(key === 'position' || isDrawingWrap(value)) &&
		value !== 'inline' &&
		isNoteStory(view.state)
	)
		return;
	const placement = image.placement;
	if (key === 'rotate') {
		if (value === 'more') {
			const shape = shapeSpecOf(node);
			const member = selectedGroupMember(view.state);
			const transform: DrawingTransform = member
				? groupMemberTransform(member.member)
				: (shape ?? drawingField(node.attrs, 'transform') ?? {});
			arrangementDialog(core, view, pos, 'rotate', String(transform.rotation ?? 0), (text) =>
				rotate(view, pos, node, Number(text)),
			);
			return;
		}
		if (value === 'left' || value === 'right' || value === 'flipH' || value === 'flipV')
			rotate(view, pos, node, value);
	} else if ((key === 'wrap' || key === 'position' || key === 'order') && isDrawingWrap(value)) {
		applyPlacement(tr, pos, setDrawingWrap(image, value, floatOrigin(view, pos)).placement);
	} else if (key === 'position' && /^(top|center|bottom)-(left|center|right)$/.test(value)) {
		applyPlacement(tr, pos, drawingPosition(image, value as DrawingPosition));
	} else if (key === 'wrap' && value === 'points') {
		if (image.anchored && !node.attrs.vmlFloat) editWrapPoints(core, view, tr, pos, image);
		return;
	} else if (key === 'wrap' && value === 'default') {
		saveDrawingWrap(
			view.dom.ownerDocument,
			node.attrs.shape ? 'shape' : 'picture',
			drawingWrapOf(image.anchored, placement),
		);
	} else if (key === 'wrap' && placement && (value === 'move' || value === 'fix')) {
		const geometry = drawingGeometry(core, view, pos);
		if (geometry)
			applyPlacement(
				tr,
				pos,
				drawingMovement(placement, value, geometry.box.y, geometry.paragraphY),
			);
	} else if (key === 'align') align(core, view, tr, positions, value);
	else if (key === 'order' && placement) order(view, tr, pos, value, placement);
	else if (key === 'group' && placement) groupSelectedShapes(core, view, tr, positions, pos, value);
	commit(view, tr);
	focusView(view);
}
