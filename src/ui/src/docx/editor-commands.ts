import { splitWithFollowingStyle } from './style-commands';
import type { DocumentModel } from 'ooxml-core/docx';
import { setDropCap } from './drop-cap-command';
import type { Command } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { undo, redo } from 'prosemirror-history';
import { isSharedDocument, wordYjsPluginKey, wordYjsUndo, wordYjsRedo } from 'ooxml-core/docx/ui';
import { baseKeymap, chainCommands, createParagraphNear, splitBlock } from 'prosemirror-commands';
import { toggleFormat } from './toggle-commands';
import { keymap } from 'prosemirror-keymap';
import type { RibbonAction } from './ribbon';
import {
	applyFont,
	applyFontColor,
	applyUnderlineColor,
	clearFormatting,
	insertTable,
	updateParagraphs,
} from './ribbon-commands';
import { applyHighlight, toggleVerticalAlign } from './inline-commands';
import { applyFontFormat, toggleCharacterBorder } from './font-format';
import { executeTableCommand } from './table-commands';
import { cellTab, cellVertical, keepCells } from './table-navigation';
import { insertHardBreak } from './hard-break-command';
import { insertPageBreak, insertColumnBreak, insertBreakCommand } from './page-break-command';
import { INSERT_COLUMN_BREAK_BINDING } from './binding-labels';
import { applyMultilingualAction } from './multilingual-ribbon';
import { adjustFontSizeOnePoint, stepFontSize } from './font-step';
import { changeCase } from './change-case';
import { setIndent } from './indent-commands';
import { applyParagraphFormat } from './paragraph-format';
import { sortParagraphs } from './sort-commands';
import { setBorders, setShading } from './paragraph-decoration';
import { formatDateTime, insertPlainText } from './insert-text-commands';
import { exitListOnEmptyEnter, indentListItem, outdentListItem } from './list-commands';
import {
	setCellBorders,
	tableBorderContext,
	type TableBorderPreset,
} from './table-border-commands';

const marks = {
	bold: toggleFormat('bold'),
	italic: toggleFormat('italic'),
	underline: toggleFormat('underline'),
	strike: toggleFormat('strike'),
};
export const editorUndo: Command = (state, dispatch, view) =>
	wordYjsPluginKey.getState(state)
		? wordYjsUndo(state, dispatch, view)
		: undo(state, dispatch, view);
export const editorRedo: Command = (state, dispatch, view) =>
	wordYjsPluginKey.getState(state)
		? wordYjsRedo(state, dispatch, view)
		: redo(state, dispatch, view);
const editable =
	(command: Command): Command =>
	(state, dispatch, view) =>
		view?.editable === false ? false : command(state, dispatch, view);

/** Runs `action` on an editable view; returns true so the key never reaches the browser. */
function runIfEditable(view: EditorView | undefined, action: (view: EditorView) => void): boolean {
	if (view?.editable) action(view);
	return true;
}

/** Word's Ctrl+L / E / R / J paragraph alignment shortcuts. */
function alignBindings(): Record<string, Command> {
	const bind =
		(value: 'left' | 'center' | 'right' | 'justify'): Command =>
		(_state, _dispatch, view) =>
			runIfEditable(view, (v) => runRibbonCommand(v, { type: 'align', value }));
	return {
		'Mod-l': bind('left'),
		'Mod-e': bind('center'),
		'Mod-r': bind('right'),
		'Mod-j': bind('justify'),
	};
}

/**
 * The base keymap's Enter also lifts an empty paragraph out of what is around it, which here is a
 * table cell: a second Enter in one would cut its table in two.
 */
const newParagraph = chainCommands(createParagraphNear, splitBlock);

/** ProseMirror bindings the editor adds on top of the base keymap; the help dialog lists these. */
export const editorBindings: Record<string, Command> = {
	'Mod-z': editorUndo,
	'Mod-y': editorRedo,
	'Mod-Shift-z': editorRedo,
	'Mod-b': marks.bold,
	'Mod-i': marks.italic,
	'Mod-u': marks.underline,
	'Mod-Shift-k': (_state, _dispatch, view) =>
		runIfEditable(view, (v) => applyFontFormat(v, { smallCaps: true })),
	'Shift-Enter': insertHardBreak,
	Enter: chainCommands(exitListOnEmptyEnter, newParagraph),
	Tab: chainCommands(indentListItem, cellTab(1)),
	'Shift-Tab': chainCommands(outdentListItem, cellTab(-1)),
	'Mod-Enter': insertPageBreak,
	[INSERT_COLUMN_BREAK_BINDING]: insertColumnBreak,
	'Ctrl-Shift-Enter': insertColumnBreak,
	...alignBindings(),
	'Ctrl-[': (_state, _dispatch, view) => runIfEditable(view, (v) => adjustFontSizeOnePoint(v, -1)),
	'Ctrl-]': (_state, _dispatch, view) => runIfEditable(view, (v) => adjustFontSizeOnePoint(v, 1)),
	'Mod-Shift-.': (_state, _dispatch, view) => runIfEditable(view, (v) => stepFontSize(v, 'grow')),
	'Mod-Shift-,': (_state, _dispatch, view) => runIfEditable(view, (v) => stepFontSize(v, 'shrink')),
	'Mod-=': (_state, _dispatch, view) =>
		runIfEditable(view, (v) => toggleVerticalAlign(v, 'subscript')),
	'Mod-Shift-=': (_state, _dispatch, view) =>
		runIfEditable(view, (v) => toggleVerticalAlign(v, 'superscript')),
	'Ctrl-Shift-Space': (_state, _dispatch, view) =>
		runIfEditable(view, (v) => insertPlainText(v, '\u00a0')),
	'Mod-Space': (_state, _dispatch, view) => runIfEditable(view, clearFormatting),
};

export function editorKeymap(showSearch: () => void, getModel?: () => DocumentModel) {
	const shortcuts = Object.fromEntries(
		Object.entries({ ...baseKeymap, ...editorBindings }).map(([key, command]) => [
			key,
			editable(
				command === baseKeymap.Backspace
					? chainCommands(keepCells(-1), command)
					: command === baseKeymap.Delete
						? chainCommands(keepCells(1), command)
						: command,
			),
		]),
	);
	return keymap({
		...shortcuts,
		ArrowUp: cellVertical(-1),
		ArrowDown: cellVertical(1),
		...(getModel && {
			Enter: editable(
				chainCommands(exitListOnEmptyEnter, splitWithFollowingStyle(getModel), newParagraph),
			),
		}),
		'Mod-f': () => {
			showSearch();
			return true;
		},
	});
}

export function runRibbonCommand(
	view: EditorView,
	action: RibbonAction,
	nextId?: (kind: string) => string,
) {
	if (!view.editable) return;
	if (
		action.type === 'paragraphDirection' ||
		action.type === 'language' ||
		action.type === 'runRtl'
	)
		applyMultilingualAction(view, action);
	else if (action.type === 'format') {
		if (action.key === 'superscript' || action.key === 'subscript')
			toggleVerticalAlign(view, action.key);
		else if (action.key === 'characterBorder') toggleCharacterBorder(view);
		else marks[action.key](view.state, view.dispatch, view);
	} else if (action.type === 'align') {
		applyParagraphFormat(view, { align: action.value });
	} else if (action.type === 'history')
		(action.key === 'undo' ? editorUndo : editorRedo)(view.state, view.dispatch, view);
	else if (action.type === 'font') {
		if (action.key === 'highlight') applyHighlight(view, action.value);
		else if (action.key === 'color') applyFontColor(view, action.value, action.theme);
		else applyFont(view, action.key, action.value);
	} else if (action.type === 'underlineColor') {
		applyUnderlineColor(view, action.value, action.theme);
	} else if (action.type === 'tableEdit') {
		// In a session the body takes the commands that suit it; a table in a header or note takes none.
		if (!nextId || isSharedDocument(view.state)) executeTableCommand(view, action.key);
	} else if (action.type === 'sort')
		sortParagraphs(
			view,
			action.order,
			view.dom.closest('[lang]')?.getAttribute('lang') ?? undefined,
		);
	else if (action.type === 'blankPage') {
		// Word's Blank Page is two page breaks: one ends this page, one ends the empty page.
		insertPageBreak(view.state, view.dispatch, view);
		insertPageBreak(view.state, view.dispatch, view);
	} else if (action.type === 'shading')
		setShading(view, action.value === 'none' ? null : action.value, action.theme);
	else if (action.type === 'borders') {
		// In a table the Borders menu draws cell edges, as in Word; elsewhere it styles paragraphs.
		const inTable = tableBorderContext(view.state) && action.preset !== 'horizontal';
		if (inTable) setCellBorders(view, action.preset as TableBorderPreset);
		else setBorders(view, action.preset);
	} else if (action.type === 'indent') setIndent(view, action.side, action.inches);
	else if (action.type === 'insertSymbol') insertPlainText(view, action.value);
	else if (action.type === 'dropCap') setDropCap(view, action.value);
	else if (action.type === 'insertDateTime')
		insertPlainText(
			view,
			formatDateTime(
				action.value,
				view.dom.closest('[lang]')?.getAttribute('lang') ?? navigator.language,
			),
		);
	else if (action.type === 'changeCase') changeCase(view, action.value);
	else if (action.type === 'fontStep') stepFontSize(view, action.direction);
	else if (action.type === 'clear') clearFormatting(view);
	else if (action.type === 'table')
		insertTable(view, nextId, {
			...(action.rows === undefined ? {} : { rows: action.rows }),
			...(action.columns === undefined ? {} : { columns: action.columns }),
		});
	else if (action.type === 'insertBreak')
		insertBreakCommand(action.kind)(view.state, view.dispatch, view);
	else if (action.type === 'paragraph') updateParagraphs(view, action.key, action.value);
}
