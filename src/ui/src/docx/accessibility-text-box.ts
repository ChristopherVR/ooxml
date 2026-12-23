// The Accessibility pane's findings inside a text box of the body. The box's in-place editor shows
// them and takes the same fixes as the body, except for a table: Table Design works on the body's
// tables only, so its header row is turned on in the box's stored blocks.
import {
	setTableLook,
	type AccessibilityIssue,
	type Table,
	type TextBoxContent,
} from 'ooxml-core/docx';
import { DEFAULT_TABLE_LOOK } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection, type Selection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { accessibilitySelection } from './accessibility-targets';
import { describedDrawing } from './arrange-selection';
import type { EditorCore } from './editor-core';
import { freeformTableReason } from './table-tab-context';
import { editableTextBox } from './text-box-story';
import { textBoxDoc, textBoxStoryAttrs } from './text-box-story-open';

/**
 * The finding as the editor of its text box places it. A box inside a header, footer, note or
 * another box has no editor of its own.
 */
export function boxedIssue(issue: AccessibilityIssue): AccessibilityIssue | undefined {
	const { location } = issue;
	return location.kind === 'textBox' && location.inside && !location.story
		? { ...issue, location: location.inside }
		: undefined;
}

/** What the selected text box holds, when it is edited in place. */
export const editableBox = (selection: Selection | undefined): TextBoxContent | undefined =>
	selection instanceof NodeSelection ? editableTextBox(selection.node) : undefined;

/** One of the box's own tables; a table in a cell of theirs is not looked for. */
const tableIn = ({ blocks }: TextBoxContent, { location }: AccessibilityIssue) =>
	blocks.find(
		(block): block is Table =>
			block.type === 'table' && location.kind === 'table' && block.id === location.tableId,
	);

/** Whether a finding inside a text box has the fix its rule has in the body. */
export function takesBoxFix(core: EditorCore, issue: AccessibilityIssue): boolean {
	const inside = boxedIssue(issue);
	const box = inside && core.view && accessibilitySelection(core.view.state.doc, issue);
	const content = editableBox(box);
	if (!inside || !content || !(box instanceof NodeSelection)) return false;
	if (inside.location.kind === 'table') return Boolean(tableIn(content, inside));
	if (inside.location.kind !== 'drawing') return true;
	const doc = textBoxDoc(box.node);
	const drawing = doc && accessibilitySelection(doc, inside);
	return Boolean(drawing && describedDrawing(drawing));
}

/** Names the first row of a table in a text box as its header, or says why it cannot be done now. */
export function turnOnBoxHeaderRow(core: EditorCore, view: EditorView, issue: AccessibilityIssue) {
	const inside = boxedIssue(issue);
	const box = accessibilitySelection(view.state.doc, issue);
	const content = editableBox(box);
	const table = inside && content && tableIn(content, inside);
	if (!table || !(box instanceof NodeSelection)) return undefined;
	const reason = freeformTableReason(core);
	if (reason) return reason;
	const next = setTableLook(table, { ...(table.look ?? DEFAULT_TABLE_LOOK), firstRow: true });
	const blocks = content.blocks.map((block) => (block === table ? next : block));
	const tr = closeHistory(view.state.tr);
	tr.setNodeMarkup(box.from, undefined, textBoxStoryAttrs(box.node, blocks));
	view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, box.from)).scrollIntoView());
	return undefined;
}
