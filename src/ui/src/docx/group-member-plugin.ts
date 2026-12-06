// One member of a drawing group or canvas selected on its own, as in Word: a click inside the
// selected group picks the member under the pointer, which the Shape Format and Arrange commands
// then change (fill, outline, text, size, rotation), Delete removes and Esc leaves for the group.
// The core edits the member in the group's own coordinates and the writer patches only it.
import {
	deleteGroupMember,
	editGroupMember,
	groupMemberBox,
	isEditableMember,
	type GroupMemberBox,
	type GroupMemberChange,
	type GroupShapeChild,
	type ShapeSpec,
} from 'ooxml-core/docx';
import { closeHistory } from 'prosemirror-history';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection, Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import { Decoration, DecorationSet, type EditorView } from 'prosemirror-view';
import { shapeSpecOf } from './print-float-locate';

interface MemberRef {
	pos: number;
	index: number;
}

export const groupMemberKey = new PluginKey<MemberRef | null>('dve-group-member');

export interface SelectedGroupMember extends MemberRef {
	node: ProseMirrorNode;
	/** The group. */
	group: ShapeSpec;
	member: GroupShapeChild;
	/** The member's box in the group's drawn pixels. */
	box: GroupMemberBox;
	size: { widthPx: number; heightPx: number };
}

const sizeOf = (node: ProseMirrorNode) => ({
	widthPx: Number(node.attrs.widthPx),
	heightPx: Number(node.attrs.heightPx),
});

function resolve(state: EditorState, ref: MemberRef | null | undefined) {
	if (!ref) return undefined;
	const { selection } = state;
	if (!(selection instanceof NodeSelection) || selection.from !== ref.pos) return undefined;
	const group = shapeSpecOf(selection.node);
	if (!group || !isEditableMember(group, ref.index)) return undefined;
	const size = sizeOf(selection.node);
	return {
		...ref,
		node: selection.node,
		group,
		member: group.groupChildren![ref.index]!,
		box: groupMemberBox(group, ref.index, size)!,
		size,
	};
}

/** The group member selected on its own, if any. */
export function selectedGroupMember(state: EditorState): SelectedGroupMember | undefined {
	return resolve(state, groupMemberKey.getState(state));
}

/** Selects the member at `index` of the group at `pos` (the group stays node-selected), or none. */
export function selectGroupMember(view: EditorView, pos: number, index: number | undefined): void {
	const tr = view.state.tr;
	if (!(tr.selection instanceof NodeSelection) || tr.selection.from !== pos)
		tr.setSelection(NodeSelection.create(tr.doc, pos));
	view.dispatch(tr.setMeta(groupMemberKey, index === undefined ? null : { pos, index }));
}

function dispatchGroup(
	view: EditorView,
	selected: SelectedGroupMember,
	group: ShapeSpec,
	member: MemberRef | null,
) {
	const tr = view.state.tr.setNodeAttribute(selected.pos, 'shape', JSON.stringify(group));
	tr.setSelection(NodeSelection.create(tr.doc, selected.pos)).setMeta(groupMemberKey, member);
	view.dispatch(closeHistory(tr));
}

/** Changes the selected member; false when no member is selected or the document is read-only. */
export function editSelectedMember(view: EditorView, change: GroupMemberChange): boolean {
	const selected = selectedGroupMember(view.state);
	if (!selected || !view.editable) return false;
	const group = editGroupMember(selected.group, selected.size, selected.index, change);
	dispatchGroup(view, selected, group, { pos: selected.pos, index: selected.index });
	return true;
}

/** Deletes the selected member; the last member deletes the whole drawing, as in Word. */
export function deleteSelectedMember(view: EditorView): boolean {
	const selected = selectedGroupMember(view.state);
	if (!selected || !view.editable) return false;
	const group = deleteGroupMember(selected.group, selected.index);
	if (group) dispatchGroup(view, selected, group, null);
	else
		view.dispatch(
			view.state.tr.delete(selected.pos, selected.pos + selected.node.nodeSize).scrollIntoView(),
		);
	return true;
}

export function groupMemberPlugin(): Plugin<MemberRef | null> {
	return new Plugin<MemberRef | null>({
		key: groupMemberKey,
		state: {
			init: () => null,
			apply(tr, value, _old, state) {
				const meta = tr.getMeta(groupMemberKey) as MemberRef | null | undefined;
				const next =
					meta !== undefined ? meta : value && { ...value, pos: tr.mapping.map(value.pos) };
				return resolve(state, next) ? next : null;
			},
		},
		props: {
			decorations(state) {
				const ref = groupMemberKey.getState(state);
				return ref
					? DecorationSet.create(state.doc, [
							Decoration.node(ref.pos, ref.pos + 1, {}, { groupMember: ref.index }),
						])
					: null;
			},
			handleKeyDown(view, event) {
				const selected = selectedGroupMember(view.state);
				if (!selected) return false;
				if (event.key === 'Escape') {
					selectGroupMember(view, selected.pos, undefined);
					return true;
				}
				if (event.key === 'Delete' || event.key === 'Backspace')
					return deleteSelectedMember(view) || true;
				const step = event.ctrlKey || event.metaKey ? 1 : 10;
				const move: Record<string, [number, number]> = {
					ArrowLeft: [-step, 0],
					ArrowRight: [step, 0],
					ArrowUp: [0, -step],
					ArrowDown: [0, step],
				};
				const delta = move[event.key];
				if (!delta) return false;
				const { box } = selected;
				editSelectedMember(view, { box: { ...box, x: box.x + delta[0], y: box.y + delta[1] } });
				return true;
			},
		},
	});
}
