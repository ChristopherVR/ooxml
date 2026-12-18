// What Change Picture and Compress Pictures share: which pictures they may give another image, and
// where a picture is after the document moved on. Loaded with either command, not with the editor.
import { canReplacePictureImage, pictureSourceMark } from 'ooxml-core/docx';
import { editRestrictionOf, inlineNodeRun, violatesControlLock } from 'ooxml-core/docx/ui';
import type { DocumentModel } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { translate, type EditorLocale } from './localization';
import { isPictureNode } from './picture-format-commands';

/** A picture in a document, by node and position: one node object can stand in several places. */
export interface PictureTarget {
	node: ProseMirrorNode;
	pos: number;
}

/** Why an edit was refused: the document's protection, or else a locked control. */
export function refusalReason(
	protection: DocumentModel['protection'],
	locale: EditorLocale,
): string {
	const restricted =
		editRestrictionOf(protection) || (protection?.enforced && protection.edit === 'forms');
	// The lock's own words, as the Content Control Properties dialog has them.
	return translate(
		locale,
		restricted ? 'Editing is restricted by document protection' : 'Contents cannot be edited',
	);
}

/** Whether the image of `node` can be replaced and saved, and the picture is not a deleted one. */
export function canReplaceImage(node: ProseMirrorNode): boolean {
	const image = isPictureNode(node) && inlineNodeRun(node)?.image;
	return (
		Boolean(image && canReplacePictureImage(image)) &&
		!node.marks.some((mark) => mark.type.name === 'deletion')
	);
}

/** The attributes of `node` that name the drawing it was read from, once its image changes. */
export const sourceAttrs = (node: ProseMirrorNode) =>
	pictureSourceMark({
		relId: String(node.attrs.relId ?? ''),
		partName: String(node.attrs.partName),
		...(node.attrs.sourcePartName ? { sourcePartName: String(node.attrs.sourcePartName) } : {}),
	});

/** Whether the guards of the editor (protection, editable ranges, locked controls) let `tr` in. */
export const letsThrough = (state: EditorState, tr: Transaction): boolean =>
	!violatesControlLock(tr, state) &&
	state.plugins.every((plugin) => plugin.spec.filterTransaction?.call(plugin, tr, state) ?? true);

/** Those of `targets` whose image the editor lets the user change, of the present document. */
export function editableTargets(
	state: EditorState,
	targets: readonly PictureTarget[],
): PictureTarget[] {
	const probe = (some: readonly PictureTarget[]) => {
		const { tr } = state;
		for (const { pos, node } of some)
			tr.setNodeMarkup(pos, undefined, { ...node.attrs, partName: `${node.attrs.partName}?` });
		return letsThrough(state, tr);
	};
	if (!targets.length || probe(targets)) return [...targets];
	return targets.length === 1 ? [] : targets.filter((target) => probe([target]));
}

/** Where the picture at `target` of `before` is in `after`, or undefined when it is gone. */
export function locatePicture(
	{ node, pos }: PictureTarget,
	before: ProseMirrorNode,
	after: ProseMirrorNode,
): number | undefined {
	if (before === after) return pos;
	const start = before.content.findDiffStart(after.content);
	const end = before.content.findDiffEnd(after.content);
	if (start === null || !end || pos < start) return pos;
	const moved = pos >= end.a ? pos + end.b - end.a : undefined;
	if (moved !== undefined && moved >= 0 && after.nodeAt(moved) === node) return moved;
	// Edited on both sides of it: found by its node, unless that stands in several places.
	const found: number[] = [];
	after.descendants((child, at) => {
		if (child === node) found.push(at);
	});
	return found.length === 1 ? found[0] : undefined;
}

/** Says over the editor why the edit was refused. */
export async function showRefusal(
	view: EditorView,
	protection: DocumentModel['protection'],
	locale: EditorLocale,
): Promise<void> {
	const { showProtectionNotice } = await import('./protection-notice');
	showProtectionNotice(view, refusalReason(protection, locale));
}
