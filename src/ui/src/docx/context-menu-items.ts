/** Pure context-menu model: which items appear, and which are disabled, for a given editor state. */
import type { EditorView } from 'prosemirror-view';
import { isSharedDocument, selectedChart } from 'ooxml-core/docx/ui';
import type { DrawingWrap } from 'ooxml-core/docx';
import { describedDrawing, isOfficeObjectSelected } from './arrange-selection';
import { linkAtSelection } from './link-commands';
import { selectedFields } from './field-commands';
import { pictureWrapOf, selectedPicturePos, VML_EDIT_REASON } from './picture-format-commands';
import { noteReferenceAtSelection, type NoteKind } from './note-commands';
import { isNoteStory, NOTE_WRAP_REASON } from './note-story';
import type { EditorLocale, LocalizationKey } from './localization';
import { repeatingItemLabel } from './repeating-item-labels';
import {
	galleryControlAt,
	repeatingItemAt,
	selectedPictureControl,
	type RepeatingItem,
} from './repeating-item-state';
import type { RibbonAction } from './ribbon-action';
import { schema } from './schema';
import {
	canExecuteTableCommand,
	tableCommandUnavailableReason,
	type TableCommand,
} from './table-commands';

export type MenuCommand =
	| { kind: 'clipboard'; op: 'cut' | 'copy' | 'paste' }
	| { kind: 'removeLink' }
	| { kind: 'toggleFieldCodes' }
	| { kind: 'ribbon'; action: RibbonAction };

export interface MenuItem {
	id: string;
	label: LocalizationKey;
	/** The label where it names something of the document. */
	text?: (locale: EditorLocale) => string;
	command: MenuCommand;
	disabled: boolean;
	/** Reason shown when the command is disabled. */
	reason?: LocalizationKey;
	/** Starts a new group; rendered as a separator. */
	separatorBefore: boolean;
	/** A heading shown before this row (Wrap Text over its choices). */
	heading?: LocalizationKey;
	/** A choice in this state (the picture's current wrapping). */
	checked?: boolean;
}

export interface MenuState {
	readOnly: boolean;
	hasSelection: boolean;
	onLink: boolean;
	inTable: boolean;
	/** The selection holds a field, or the caret is in one: Update Field and Toggle Field Codes. */
	onField?: boolean;
	/** An editable chart is selected: Edit Data and Format Chart Area appear. */
	onChart?: boolean;
	/** An object that takes alternative text is selected. */
	onDrawing?: boolean;
	/** An embedded Office file is selected: Edit Object appears. */
	onObject?: boolean;
	/** The Wrap Text choice of the selected picture; set only while a picture is selected. */
	pictureWrap?: DrawingWrap;
	vmlFloat?: true;
	/** A picture of a footnote or endnote, which cannot float. */
	staysInline?: true;
	/** The caret touches a note reference or is in a note's text: Convert to Endnote/Footnote. */
	onNote?: { kind: NoteKind; id: string } | undefined;
	/** The repeating section item the caret is in. */
	repeatingItem?: RepeatingItem | undefined;
	/** A picture content control is selected. */
	onPictureControl?: boolean;
	onGalleryControl?: boolean;
	/** The browser exposes an async clipboard read API. */
	canReadClipboard: boolean;
	canTable(command: TableCommand): boolean;
	/** Others edit the document too. */
	shared?: boolean;
}

const TABLE_ITEMS: [TableCommand, LocalizationKey][] = [
	['rowBefore', 'Insert row above'],
	['rowAfter', 'Insert row below'],
	['deleteRow', 'Delete row'],
	['columnBefore', 'Insert column left'],
	['columnAfter', 'Insert column right'],
	['insertCellsDown', 'Insert cells'],
	['deleteColumn', 'Delete column'],
	['deleteCellsUp', 'Delete cells'],
	['mergeCells', 'Merge cells'],
	['splitCell', 'Split cells'],
	['deleteTable', 'Delete table'],
];

/** Table items that open a dialog rather than run at once. */
const TABLE_DIALOGS: Partial<Record<TableCommand, 'splitCells' | 'deleteCells' | 'insertCells'>> = {
	splitCell: 'splitCells',
	deleteCellsUp: 'deleteCells',
	insertCellsDown: 'insertCells',
};
const DIALOG_ALTERNATIVES: Partial<Record<TableCommand, TableCommand[]>> = {
	deleteCellsUp: ['deleteCellsLeft', 'deleteRow', 'deleteColumn'],
	insertCellsDown: ['insertCellsRight', 'rowBefore', 'columnBefore'],
};

const WRAP_ITEMS: [DrawingWrap, LocalizationKey][] = [
	['inline', 'In Line with Text'],
	['square', 'Square'],
	['tight', 'Tight'],
	['through', 'Through'],
	['topAndBottom', 'Top and Bottom'],
	['behind', 'Behind Text'],
	['front', 'In Front of Text'],
];

/** Items for the current state; table items only exist while the selection is in a table. */
export function computeMenuItems(state: MenuState): MenuItem[] {
	const groups: Omit<MenuItem, 'separatorBefore'>[][] = [];
	const clip = (op: 'cut' | 'copy' | 'paste', label: LocalizationKey, disabled: boolean) => ({
		id: op,
		label,
		command: { kind: 'clipboard', op } as const,
		disabled,
		...(op === 'paste' && !state.canReadClipboard && !state.readOnly
			? { reason: 'menu.pasteUnavailable' as const }
			: {}),
	});
	groups.push([
		clip('cut', 'menu.cut', state.readOnly || !state.hasSelection),
		clip('copy', 'menu.copy', !state.hasSelection),
		clip('paste', 'menu.paste', state.readOnly || !state.canReadClipboard),
	]);
	const link = (id: string, label: LocalizationKey, command: MenuCommand) => ({
		id,
		label,
		command,
		disabled: state.readOnly,
	});
	const insertLink = { kind: 'ribbon', action: { type: 'link' } } as const;
	groups.push(
		state.onLink
			? [
					link('link-edit', 'menu.editLink', insertLink),
					link('link-remove', 'Remove link', { kind: 'removeLink' }),
				]
			: [link('link-insert', 'Insert link', insertLink)],
	);
	if (state.onField)
		groups.push([
			link('field-update', 'menu.updateField', {
				kind: 'ribbon',
				action: { type: 'toc', key: 'fields', selection: true },
			}),
			{
				...link('field-codes', 'menu.toggleFieldCodes', { kind: 'toggleFieldCodes' }),
				disabled: false,
			},
		]);
	groups.push([
		link('comment-add', 'Add comment', {
			kind: 'ribbon',
			action: { type: 'comments', key: 'add' },
		}),
	]);
	if (state.onPictureControl)
		groups.push([
			link('control-picture', 'Choose Picture…', {
				kind: 'ribbon',
				action: { type: 'controlPicture' },
			}),
		]);
	if (state.onGalleryControl)
		groups.push([
			link('control-gallery', 'Choose Building Block…', {
				kind: 'ribbon',
				action: { type: 'controlGallery' },
			}),
		]);
	if (state.repeatingItem) {
		const { title, fixed, count, lockedTable } = state.repeatingItem;
		const reason = fixed
			? 'The section does not allow items to be added or deleted.'
			: lockedTable && 'The rows of this table cannot be changed.';
		const item = (
			key: 'before' | 'after' | 'delete',
			label: LocalizationKey,
			why: LocalizationKey | false,
		) => ({
			...link(`repeating-${key}`, label, {
				kind: 'ribbon',
				action: { type: 'repeatingItem', key },
			}),
			text: (locale: EditorLocale) => repeatingItemLabel(locale, key, title),
			...(why && { disabled: true, reason: why }),
		});
		groups.push([
			item('before', 'Insert {item} Before', reason),
			item('after', 'Insert {item} After', reason),
			item(
				'delete',
				'Delete {item}',
				reason || (count < 2 && 'A repeating section keeps at least one item.'),
			),
		]);
	}
	if (state.onNote) {
		const { kind, id } = state.onNote;
		groups.push([
			link('note-convert', kind === 'footnote' ? 'Convert to Endnote' : 'Convert to Footnote', {
				kind: 'ribbon',
				action: { type: 'convertNotes', selection: { kind, id } },
			}),
		]);
	}
	if (state.onChart)
		groups.push([
			link('chart-data', 'Edit Data', {
				kind: 'ribbon',
				action: { type: 'formatDialog', kind: 'chartData' },
			}),
			link('chart-format', 'Format Chart Area...', {
				kind: 'ribbon',
				action: { type: 'chart', key: 'format' },
			}),
		]);
	// A read-only document still shows what is in the object, as a copy.
	if (state.onObject)
		groups.push([
			{
				...link('object-edit', 'Edit Object', { kind: 'ribbon', action: { type: 'openObject' } }),
				disabled: false,
			},
		]);
	if (state.pictureWrap)
		groups.push(
			WRAP_ITEMS.map(([wrap, label], index) => ({
				id: `picture-wrap-${wrap}`,
				label,
				command: { kind: 'ribbon', action: { type: 'picture', key: 'wrap', value: wrap } } as const,
				disabled:
					state.readOnly ||
					(wrap === 'inline' ? state.vmlFloat === true : state.staysInline === true),
				...(state.vmlFloat && wrap === 'inline' ? { reason: VML_EDIT_REASON } : {}),
				...(state.staysInline && wrap !== 'inline' ? { reason: NOTE_WRAP_REASON } : {}),
				checked: state.pictureWrap === wrap,
				...(index === 0 ? { heading: 'Wrap text' as const } : {}),
			})),
			[
				{
					...link('picture-edit-points', 'Edit Wrap Points', {
						kind: 'ribbon',
						action: { type: 'arrange', key: 'wrap', value: 'points' },
					}),
					disabled: state.readOnly || Boolean(state.vmlFloat) || state.pictureWrap === 'inline',
				},
				link('picture-format', 'Format picture', {
					kind: 'ribbon',
					action: { type: 'formatPicture' },
				}),
			],
		);
	if (state.onDrawing)
		groups.push([
			link('alt-text', 'Alt Text', {
				kind: 'ribbon',
				action: { type: 'arrange', key: 'alt', value: '' },
			}),
		]);
	if (state.inTable)
		groups.push(
			TABLE_ITEMS.map(([key, label]) => {
				const dialog = TABLE_DIALOGS[key];
				// A cells dialog also offers whole rows and columns, so it opens when either can go.
				const offered = dialog ? [key, ...(DIALOG_ALTERNATIVES[key] ?? [])] : [key];
				const disabled = state.readOnly || !offered.some((command) => state.canTable(command));
				const reason = disabled && tableCommandUnavailableReason(key, state.shared);
				return {
					id: `table-${key}`,
					label,
					command: dialog
						? ({ kind: 'ribbon', action: { type: 'formatDialog', kind: dialog } } as const)
						: ({ kind: 'ribbon', action: { type: 'tableEdit', key } } as const),
					disabled,
					...(reason ? { reason } : {}),
				};
			}),
		);
	return groups.flatMap((group, index) =>
		group.map((item, position) => ({ ...item, separatorBefore: index > 0 && position === 0 })),
	);
}

function selectionInTable(view: EditorView): boolean {
	const { $from } = view.state.selection;
	for (let depth = $from.depth; depth > 0; depth--)
		if ($from.node(depth).type === schema.nodes.table) return true;
	return false;
}

function pictureWrapState(
	view: EditorView,
): Pick<MenuState, 'pictureWrap' | 'vmlFloat' | 'staysInline'> {
	const pos = selectedPicturePos(view.state);
	const node = pos === undefined ? null : view.state.doc.nodeAt(pos);
	return node
		? {
				pictureWrap: pictureWrapOf(node),
				...(node.attrs.vmlFloat ? { vmlFloat: true } : {}),
				...(isNoteStory(view.state) ? { staysInline: true } : {}),
			}
		: {};
}

/**
 * The menu state of `view`. `activeNote` is the note whose own text `view` edits: Word offers
 * Convert to Endnote/Footnote there as well as beside the note's reference.
 */
export function menuStateFromView(
	view: EditorView,
	readOnly: boolean,
	activeNote?: { kind: NoteKind; id: string },
): MenuState {
	return {
		readOnly: readOnly || !view.editable,
		hasSelection: !view.state.selection.empty,
		onLink: Boolean(linkAtSelection(view)),
		inTable: selectionInTable(view),
		onField: selectedFields(view.state).length > 0,
		onChart: Boolean(selectedChart(view.state)?.editable),
		onDrawing: Boolean(describedDrawing(view.state.selection)),
		onObject: isOfficeObjectSelected(view.state.selection),
		...pictureWrapState(view),
		repeatingItem: repeatingItemAt(view.state),
		onPictureControl: Boolean(selectedPictureControl(view.state)),
		onGalleryControl: Boolean(galleryControlAt(view.state)),
		onNote: noteReferenceAtSelection(view) ?? activeNote,
		canReadClipboard:
			typeof navigator !== 'undefined' &&
			(typeof navigator.clipboard?.read === 'function' ||
				typeof navigator.clipboard?.readText === 'function'),
		canTable: (command) => canExecuteTableCommand(view, command),
		shared: isSharedDocument(view.state),
	};
}
