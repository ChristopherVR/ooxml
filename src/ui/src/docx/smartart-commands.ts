// SmartArt in the editor: applying a SmartArt Design or text pane command to the selected diagram
// (`smartart-selection.ts`) through the core (`editDocxDiagram`), and inserting a new one. Every
// change is one ProseMirror transaction on the image node's `diagram` attribute, so undo and redo
// go through the editor's history and collaboration like any other edit.
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	editDocxDiagram,
	type DocxDiagram,
	type DocxDiagramEdit,
	type InlineImage,
} from 'ooxml-core/docx';
import { diagramNodeOutline } from 'ooxml-core/diagram/ui';
import type { OfficeSmartArtTextNode } from '../smartart/smartart-text-pane';
import { schema } from './schema';
import { selectedDiagram } from './smartart-selection';

/** Replaces the diagram at `pos` in one undoable step and keeps it selected. */
export function replaceDiagram(view: EditorView, pos: number, diagram: DocxDiagram): boolean {
	const node = view.state.doc.nodeAt(pos);
	if (!view.editable || !node || node.type !== schema.nodes.image) return false;
	const tr = view.state.tr.setNodeMarkup(pos, undefined, {
		...node.attrs,
		diagram: JSON.stringify(diagram),
	});
	view.dispatch(closeHistory(tr.setSelection(NodeSelection.create(tr.doc, pos))));
	return true;
}

/**
 * Applies one command to the selected diagram. Returns the node the command created or acted on
 * (for the text pane's focus), or undefined when nothing changed.
 */
export function runDiagramEdit(view: EditorView, edit: DocxDiagramEdit): string | undefined {
	const selected = selectedDiagram(view.state);
	if (!selected || !view.editable) return undefined;
	const result = editDocxDiagram(selected.diagram, edit);
	if (!result.changed) return undefined;
	replaceDiagram(view, selected.pos, result.diagram);
	return result.nodeId ?? '';
}

/** Typing in the text pane: consecutive keystrokes join one undo step, as in Word. */
export function setDiagramNodeText(view: EditorView, nodeId: string, text: string): boolean {
	const selected = selectedDiagram(view.state);
	if (!selected || !view.editable) return false;
	const result = editDocxDiagram(selected.diagram, { kind: 'text', nodeId, text });
	if (!result.changed) return false;
	const node = view.state.doc.nodeAt(selected.pos);
	if (!node) return false;
	const tr = view.state.tr.setNodeMarkup(selected.pos, undefined, {
		...node.attrs,
		diagram: JSON.stringify(result.diagram),
	});
	view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, selected.pos)));
	return true;
}

/** Inserts a new SmartArt at the selection, as its own paragraph content, and selects it. */
export function insertDiagram(view: EditorView, image: InlineImage): boolean {
	if (!view.editable || !image.diagram) return false;
	const node = schema.nodes.image.create({
		relId: '',
		partName: '',
		contentType: image.contentType,
		widthPx: image.widthPx,
		heightPx: image.heightPx,
		anchored: false,
		unsupported: 'SmartArt',
		diagram: JSON.stringify(image.diagram),
	});
	const tr = view.state.tr.replaceSelectionWith(node, false);
	const pos = tr.mapping.map(view.state.selection.from, -1);
	const at = tr.doc.nodeAt(pos)?.type === schema.nodes.image ? pos : pos - 1;
	if (tr.doc.nodeAt(at)?.type === schema.nodes.image)
		tr.setSelection(NodeSelection.create(tr.doc, at));
	view.dispatch(closeHistory(tr.scrollIntoView()));
	return true;
}

/** The diagram's nodes as text pane lines, with their depth below the top level. */
export function diagramOutline(diagram: DocxDiagram): OfficeSmartArtTextNode[] {
	return diagramNodeOutline(diagram.nodes);
}
