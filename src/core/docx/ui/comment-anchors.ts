import type { Mark, Node } from 'prosemirror-model';
import { inlineRunProperties } from './inline-run-properties';

/** Union comment anchors from independent marks, including legacy grouped-id marks. */
export function commentIdsFromMarks(marks: readonly Mark[]): string[] {
	if (marks.length === 0) return [];
	let ids: Set<string> | undefined;
	for (let i = 0; i < marks.length; i++) {
		const mark = marks[i]!;
		if (mark.type.name !== 'comment' || !Array.isArray(mark.attrs.ids)) continue;
		for (const id of mark.attrs.ids) {
			if (typeof id === 'string' && id) {
				if (!ids) ids = new Set<string>();
				ids.add(id);
			}
		}
	}
	return ids ? [...ids].sort() : [];
}

/** Imported inline elements retain anchors in run metadata rather than element marks. */
export function commentIdsFromNode(node: Node): string[] {
	if (node.type.name === 'commentPoint')
		return typeof node.attrs.id === 'string' && node.attrs.id ? [node.attrs.id] : [];
	const marks = node.marks;
	if (marks.length === 0 && (node.isText || !node.type.spec.attrs?.format)) return [];
	for (let i = 0; i < marks.length; i++) {
		const mark = marks[i]!;
		if (mark.type.name === 'inlineCommentAnchors') {
			return [...new Set(mark.attrs.ids as string[])].sort();
		}
	}
	const markIds = commentIdsFromMarks(marks);
	const imported =
		!node.isText && node.type.spec.attrs?.format ? inlineRunProperties(node).commentIds : undefined;
	if (!imported || imported.length === 0) return markIds;
	const ids = new Set(markIds);
	for (const id of imported) if (typeof id === 'string' && id) ids.add(id);
	return [...ids].sort();
}
