import type { DocumentModel, ThemeCatalog } from 'ooxml-core/docx';
import { lazyDialog } from './lazy-dialog';
import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog';
import type { EditorLocale } from './localization';
import type { WatermarkHost } from './watermark-dialog';
import type { PageBordersHost } from './page-borders-dialog';
import type { PageSetupHost } from './page-setup-dialog';
import type { ZoomHost } from './zoom-dialog';
import type { LineNumberHost } from './line-number-dialog';
import type { ConvertNotesHost } from './convert-notes-dialog';
import type { ColumnsHost } from './columns-dialog';
import { selectedTextBox } from './text-box-commands';
import type { FormattingRestrictionsHost } from './formatting-restrictions-dialog';
import type { RestrictEditingHost } from './restrict-editing-pane';
import type { BookmarkStories } from './story-bookmarks';
import type { DocumentInspectorHost } from './document-inspector-dialog';

/** In the order their elements have in the editor. */
const KINDS = [
	'font',
	'paragraph',
	'bookmark',
	'caption',
	'crossReference',
	'zoom',
	'pageSetup',
	'borders',
	'tableProperties',
	'splitCells',
	'deleteCells',
	'insertCells',
	'pasteSpecial',
	'watermark',
	'pageBorders',
	'textBox',
	'contentControl',
	'equation',
	'shapeText',
	'lineNumbers',
	'dropCap',
	'convertNotes',
	'columns',
	'multilevelList',
	'insertChart',
	'changeChartType',
	'chartData',
	'restrictEditing',
	'formattingRestrictions',
	'inspectDocument',
	'phoneticGuide',
	'textEffects',
	'tracking',
] as const;
export type FormatDialogKind = (typeof KINDS)[number];

export interface FormatDialogsHost {
	view(): EditorView | undefined;
	reportError?(error: Error): void;
	/** Inserts a picture at the selection, for Paste Special's picture formats. */
	insertPicture?(this: void, file: File): Promise<boolean>;
	/** Header/footer edits use the main document's history; notes use their own. */
	historyView?(): EditorView | undefined;
	/** Recording preferences always belong to the main document, including while editing a story. */
	reviewView?(): EditorView | undefined;
	model(): DocumentModel;
	/** Whether edits are recorded as tracked changes. */
	recordsChanges?(): boolean;
	canDefineList?(): boolean;
	/** Page Setup edits the section holding the selection. */
	pageSetup?: Omit<PageSetupHost, 'restoreFocus'>;
	/** View > Zoom: the current zoom and how to change it. */
	zoom?: Omit<ZoomHost, 'restoreFocus'>;
	lineNumbers?: Omit<LineNumberHost, 'restoreFocus'>;
	pageBorders?: Omit<PageBordersHost, 'restoreFocus'>;
	watermark?: Omit<WatermarkHost, 'restoreFocus'>;
	columns?: Omit<ColumnsHost, 'restoreFocus'>;
	/** References > Footnotes > Convert Notes. */
	convertNotes?: Omit<ConvertNotesHost, 'restoreFocus'>;
	/** Review > Restrict Editing: the document's protection and how to change it. */
	restrictEditing?: Omit<RestrictEditingHost, 'view' | 'chooseStyles'>;
	/** Review > Restrict Editing > Formatting restrictions > Settings. */
	formattingRestrictions?: Pick<FormattingRestrictionsHost, 'canEdit' | 'store'>;
	/** Insert > Bookmark: the bookmarks of every story; without it, those of the view. */
	bookmarks?(this: void): Promise<BookmarkStories>;
	/** File > Info > Inspect Document: removing what the inspector finds. */
	inspector?(this: void): Promise<Omit<DocumentInspectorHost, 'model' | 'restoreFocus'>>;
	/** The document theme, for chart previews. */
	theme?(): ThemeCatalog | undefined;
	/** The host's font names for the Font dialog (`customization.fontFamilies`); none: Word's. */
	fontFamilies?(): readonly string[] | undefined;
}

/** The Font and Paragraph dialogs opened from the ribbon's group launchers. */
export class FormatDialogs {
	private readonly dialogs: Record<FormatDialogKind, FormatDialog>;

	constructor(private readonly host: FormatDialogsHost) {
		// Each dialog is made on first open, by a module loaded then, so an editor that never opens
		// one does not download it. `lazyDialog` holds the open while the module loads.
		this.dialogs = Object.fromEntries(
			KINDS.map((kind) => [
				kind,
				lazyDialog(
					() =>
						import('./format-dialog-makers').then((makers) =>
							makers.makeFormatDialog(kind, host, (other, opener) =>
								this.dialogs[other].open(opener),
							),
						),
					(error) => host.reportError?.(error),
				),
			]),
		) as Record<FormatDialogKind, FormatDialog>;
	}

	/** The Restrict Editing pane docks beside the page; the shell mounts it, not the frame. */
	get restrictEditingPane(): HTMLElement {
		return this.dialogs.restrictEditing.element;
	}

	get elements(): HTMLElement[] {
		return Object.values(this.dialogs).map((dialog) => dialog.element);
	}

	get list(): FormatDialog[] {
		return Object.values(this.dialogs);
	}

	/** Opens `kind`, closing the other one first. */
	open(requested: FormatDialogKind, opener?: HTMLElement): void {
		// A simple text box is drawn as a shape, but its text is edited in the Text Box dialog.
		const view = this.host.view();
		const kind =
			requested === 'shapeText' && view && selectedTextBox(view.state) ? 'textBox' : requested;
		for (const [name, dialog] of Object.entries(this.dialogs))
			if (name !== kind && dialog.isOpen) dialog.close();
		this.dialogs[kind].open(opener);
	}

	closeAll(): void {
		for (const dialog of this.list) if (dialog.isOpen) dialog.close();
	}

	setLocale(locale: EditorLocale): void {
		for (const dialog of this.list) dialog.setLocale(locale);
	}
}
