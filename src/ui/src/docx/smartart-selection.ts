// Which SmartArt the selection is on. Light on purpose: the editor asks on every refresh, and a
// document without a diagram must not load the SmartArt engine to get "none" for an answer.
import type { DocxDiagram } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection, type EditorState } from 'prosemirror-state';
import { schema } from './schema';

export interface SelectedDiagram {
	/** Position of the image node that holds the diagram. */
	pos: number;
	diagram: DocxDiagram;
	widthPx: number;
	heightPx: number;
}

export function parseDiagram(value: unknown): DocxDiagram | undefined {
	if (typeof value !== 'string') return undefined;
	try {
		const diagram: unknown = JSON.parse(value);
		return typeof diagram === 'object' && diagram !== null ? (diagram as DocxDiagram) : undefined;
	} catch {
		return undefined;
	}
}

/** The image node the selection is on when it carries a `diagram`, without parsing it. */
export function selectedDiagramNode(state: EditorState): ProseMirrorNode | undefined {
	const { selection } = state;
	return selection instanceof NodeSelection &&
		selection.node.type === schema.nodes.image &&
		typeof selection.node.attrs.diagram === 'string'
		? selection.node
		: undefined;
}

/** The SmartArt the selection is on (an image atom carrying a `diagram`), if any. */
export function selectedDiagram(state: EditorState): SelectedDiagram | undefined {
	const node = selectedDiagramNode(state);
	const diagram = node && parseDiagram(node.attrs.diagram);
	if (!node || !diagram) return undefined;
	return {
		pos: state.selection.from,
		diagram,
		widthPx: Number(node.attrs.widthPx),
		heightPx: Number(node.attrs.heightPx),
	};
}
