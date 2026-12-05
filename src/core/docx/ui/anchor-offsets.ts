// Anchors (text-anchors.ts) count characters as the writer does; the editor counts node sizes. The
// two differ where a model run has no editor node of its own size (a comment at a caret is an
// editor node but no character), so anchors are converted per paragraph when the document moves
// between the model and the editor.
import { Fragment, type Node as ProseMirrorNode } from 'prosemirror-model';
import { positionText } from '../inline-marker-positions';
import type { TextRun } from '../model';
import type { TextAnchor } from '../text-anchors';
import { appendInlineNode } from './run-adapter';

interface Piece {
	editor: number;
	model: number;
	editorSize: number;
	modelSize: number;
	text: boolean;
}

function modelLength(child: ProseMirrorNode): number {
	if (child.isText) return child.text!.length;
	const runs: TextRun[] = [];
	appendInlineNode(runs, child);
	return runs.reduce((sum, run) => sum + positionText(run).length, 0);
}

function pieces(content: Fragment): Piece[] {
	const result: Piece[] = [];
	let editor = 0;
	let model = 0;
	content.forEach((child) => {
		const modelSize = modelLength(child);
		result.push({ editor, model, editorSize: child.nodeSize, modelSize, text: child.isText });
		editor += child.nodeSize;
		model += modelSize;
	});
	return result;
}

/** Converts each anchor's offset with `convert`, given the paragraph's pieces. */
function convert(
	content: Fragment | readonly ProseMirrorNode[],
	anchors: readonly TextAnchor[],
	from: 'editor' | 'model',
): TextAnchor[] {
	const list = pieces(content instanceof Fragment ? content : Fragment.from([...content]));
	const to = from === 'editor' ? 'model' : 'editor';
	const sizeFrom = from === 'editor' ? 'editorSize' : 'modelSize';
	const sizeTo = from === 'editor' ? 'modelSize' : 'editorSize';
	const total = list.reduce((sum, piece) => sum + piece[sizeTo], 0);
	const offset = (value: number): number => {
		for (const piece of list) {
			const start = piece[from];
			const end = start + piece[sizeFrom];
			if (value < start || value > end) continue;
			if (piece.text) return piece[to] + (value - start);
			if (value === start) return piece[to];
			if (value === end && piece[sizeFrom] > 0) return piece[to] + piece[sizeTo];
		}
		return value <= 0 ? 0 : total;
	};
	return anchors.map((anchor) => ({ ...anchor, offset: offset(anchor.offset) }));
}

/** Model anchors of a paragraph whose editor content is `content`, at editor offsets. */
export const anchorsToEditor = (
	content: Fragment | readonly ProseMirrorNode[],
	anchors: readonly TextAnchor[],
): TextAnchor[] => convert(content, anchors, 'model');

/** Editor anchors of a paragraph node, at model offsets. */
export const anchorsToModel = (
	content: Fragment | readonly ProseMirrorNode[],
	anchors: readonly TextAnchor[],
): TextAnchor[] => convert(content, anchors, 'editor');
