// The selected member of a drawing group on the editing surface: a dashed frame over the member
// with a resize handle, and the pointer gestures Word gives a selected group (a click picks the
// member under the pointer, a drag moves it). Pointer moves are divided by the on-screen zoom.
import {
	groupMemberAt,
	groupMemberBox,
	groupMemberTransform,
	hasEditableMembers,
	type ShapeSpec,
} from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Decoration, EditorView } from 'prosemirror-view';
import { editSelectedMember, selectGroupMember } from './group-member-plugin';
import { shapeSpecOf } from './print-float-locate';
import { createResizeHandle } from './resize-handle';

const MIN_SIZE = 4;

export interface GroupMemberOverlay {
	element: HTMLElement;
	/** Draws the frame for the member the decorations name, or hides it. */
	update(node: ProseMirrorNode, decorations: readonly Decoration[]): void;
	/** Whether the event belongs to the overlay (ProseMirror leaves it alone). */
	owns(event: Event): boolean;
}

const memberOf = (decorations: readonly Decoration[]): number | undefined =>
	decorations
		.map((decoration) => (decoration.spec as { groupMember?: number }).groupMember)
		.find((index) => index !== undefined);

export function createGroupMemberOverlay(
	view: EditorView,
	dom: HTMLElement,
	getPos: () => number | undefined,
	isSelected: () => boolean,
): GroupMemberOverlay {
	let node: ProseMirrorNode | undefined;
	let member: number | undefined;
	const frame = document.createElement('span');
	frame.className = 'dve-group-member';
	frame.setAttribute('aria-hidden', 'true');
	const size = () => ({
		widthPx: Number(node?.attrs.widthPx),
		heightPx: Number(node?.attrs.heightPx),
	});
	const spec = (): ShapeSpec | undefined => (node ? shapeSpecOf(node) : undefined);
	const boxOf = () => {
		const group = spec();
		return group && member !== undefined ? groupMemberBox(group, member, size()) : undefined;
	};
	const zoom = () => dom.getBoundingClientRect().width / Math.max(1, dom.offsetWidth) || 1;
	const place = (box: { x: number; y: number; width: number; height: number }) => {
		const group = spec();
		const child = group && member !== undefined ? group.groupChildren?.[member] : undefined;
		const turn = child ? groupMemberTransform(child) : {};
		frame.style.left = `${box.x}px`;
		frame.style.top = `${box.y}px`;
		frame.style.width = `${box.width}px`;
		frame.style.height = `${box.height}px`;
		frame.style.transform = turn.rotation ? `rotate(${turn.rotation}deg)` : '';
	};
	const handle = createResizeHandle('dve-group-member-handle', {
		editable: () => view.editable && member !== undefined,
		size: () => {
			const box = boxOf();
			return { width: Math.round(box?.width ?? 0), height: Math.round(box?.height ?? 0) };
		},
		min: MIN_SIZE,
		keepRatio: (event) => event.shiftKey || Boolean(spec()?.groupChildren?.[member!]?.picture),
		zoomOf: () => dom,
		preview: (width, height) => {
			const box = boxOf();
			if (box) place({ ...box, width, height });
		},
		commit: (width, height) => {
			const box = boxOf();
			if (box) editSelectedMember(view, { box: { ...box, width, height } });
		},
	});
	frame.append(handle);

	const drag = (
		event: PointerEvent,
		start: { x: number; y: number; width: number; height: number },
	) => {
		const scale = zoom();
		let moved = { ...start };
		const move = (next: PointerEvent) => {
			moved = {
				...start,
				x: start.x + (next.clientX - event.clientX) / scale,
				y: start.y + (next.clientY - event.clientY) / scale,
			};
			place(moved);
		};
		const up = () => {
			window.removeEventListener('pointermove', move);
			window.removeEventListener('pointerup', up);
			if (moved.x !== start.x || moved.y !== start.y)
				editSelectedMember(view, {
					box: { ...moved, x: Math.round(moved.x), y: Math.round(moved.y) },
				});
		};
		window.addEventListener('pointermove', move);
		window.addEventListener('pointerup', up);
	};

	const consumed = new WeakSet<Event>();
	dom.addEventListener('pointerdown', (event) => {
		const group = spec();
		const pos = getPos();
		if (event.button !== 0 || !isSelected() || pos === undefined || !hasEditableMembers(group))
			return;
		if (event.target instanceof Node && handle.contains(event.target)) return;
		const rect = dom.getBoundingClientRect();
		const scale = zoom();
		const point = { x: (event.clientX - rect.left) / scale, y: (event.clientY - rect.top) / scale };
		const index = groupMemberAt(group!, point, size());
		if (index === undefined) {
			// Outside every member: the group stays selected.
			if (member !== undefined) selectGroupMember(view, pos, undefined);
			return;
		}
		event.preventDefault();
		event.stopPropagation();
		consumed.add(event);
		if (index !== member) selectGroupMember(view, pos, index);
		const box = groupMemberBox(group!, index, size());
		if (box && view.editable) drag(event, box);
	});

	return {
		element: frame,
		update(next, decorations) {
			node = next;
			member = memberOf(decorations);
			const box = boxOf();
			frame.hidden = !box;
			if (box) place(box);
		},
		owns: (event) =>
			consumed.has(event) || (event.target instanceof Node && frame.contains(event.target)),
	};
}
