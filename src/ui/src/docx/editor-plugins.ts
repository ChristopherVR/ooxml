import type { AutoCorrectOptions, DocumentModel } from 'ooxml-core/docx';
import type { EditorLocale } from './localization';
import { DEFAULT_REVIEW_MARKUP, type ReviewMarkup } from './review-balloons';
import { history } from 'prosemirror-history';
import { keymap } from 'prosemirror-keymap';
import type { Plugin } from 'prosemirror-state';
import { editorKeymap } from './editor-commands';
import {
	commentLifecyclePlugin,
	type CommentThreadStore,
	contentControlPlugin,
	type EditingUser,
	fieldGuardPlugin,
	fieldSelectPlugin,
	type FieldSelection,
	forcesTrackChanges,
	formFieldGuardPlugin,
	positionalTabInputPlugin,
	symbolFontPlugin,
	cellTextSelectionPlugin,
	tableStructureGuardPlugin,
} from 'ooxml-core/docx/ui';
import { contentControlViewPlugin } from './content-control-view';
import { formFieldMacrosPlugin } from './form-field-macros';
import { formFieldViewPlugin } from './form-field-view';
import { editableRegionViewPlugin } from './editable-region-view';
import { tabStopsPlugin } from './tab-stops-view';
import { noteNumberingPlugin } from './note-commands';
import { othersChangesPlugin } from './others-changes';
import { paragraphStylesPlugin } from './paragraph-styles';
import { reviewDisplayPlugin, type ReviewDisplayMode } from './review-display';
import { runStylesPlugin } from './run-styles';
import { sectionBreaksPlugin } from './section-commands';
import { trackChangesPlugin } from './track-changes-mode';
import { reviewRunMarksPlugin } from './review-run-marks';
import { wordPastePlugin } from './word-paste';
import { paragraphDropPlugin } from './paragraph-drop';
import { autoCorrectPlugin } from './autocorrect-plugin';
import { PasteController, pasteOptionsPlugin } from './paste-options';
import { pasteOptionsButtonPlugin, type PasteOptionsButtonHost } from './paste-options-button';
import { repeatingItemButtonPlugin, type RepeatingItemButtonHost } from './repeating-item-button';
import { matchSelectionPlugin } from './match-selection';
import { tableCellSelectionPlugin } from './table-cell-selection';
import { inkPastePlugin } from './ink-paste';
import { keyboardCaretPlugin } from './keyboard-caret';
import { bookmarkAnchorsPlugin } from './bookmark-anchors';
import { bookmarkMarksPlugin } from './bookmark-marks-view';
import { forcedTrackingPlugin } from './forced-tracking';
import { protectionPlugin } from './protection-controls';

/** Word's paste: its HTML read as Word means it, Paste Options after it, Paste Special. */
function pastePlugins(host: BodyPluginHost): Plugin[] {
	const controller = new PasteController();
	return [
		paragraphDropPlugin(),
		wordPastePlugin(
			() => host.model(),
			() => (controller.option === 'merge' ? 'merge' : 'source'),
			() => controller.payload?.pictures,
			host.yjs ? 'notes' : true,
		),
		pasteOptionsPlugin(controller),
		inkPastePlugin(),
		...(host.pasteOptions ? [pasteOptionsButtonPlugin(host.pasteOptions)] : []),
		keymap({ 'Mod-Alt-v': () => (host.pasteSpecial?.(), Boolean(host.pasteSpecial)) }),
	];
}

/** What the body editor's plugins read from the editor element. */
export interface BodyPluginHost {
	model(): DocumentModel;
	/** The editor's locale, for marks drawn in the document (section breaks). */
	locale(): EditorLocale;
	autoCorrectOptions(): AutoCorrectOptions;
	/** Object URL of a picture bullet's image part, when its bytes are loaded. */
	pictureUrl?(partName: string, contentType: string): string | undefined;
	reviewAuthor(): string;
	/** Who the host says is editing, whose exceptions open in a protected document. */
	protectionUser?(): EditingUser | undefined;
	/** `customization.forceTrackChanges`: recording stays on (see `forced-tracking.ts`). */
	forceTrackChanges?(): boolean;
	highlightEditableRegions?(): boolean;
	/** Whether each field is one unit whose result cannot be edited. */
	atomicFields?(): boolean;
	/** Whether run formatting may change inside content-locked controls. */
	contentLockAllowsFormatting?(): boolean;
	/** The selection came onto another field. */
	fieldSelect?(field: FieldSelection): void;
	/** Runs the macros a form names for leaving one of its fields and entering another. */
	formFieldMacros?(names: readonly string[]): void;
	reviewDisplayMode(): ReviewDisplayMode;
	/** Review > Show Markup (formatting and reviewers); everything when absent. */
	reviewMarkup?(): ReviewMarkup;
	insertNote(kind: 'footnote' | 'endnote'): void;
	showSearch(): void;
	/** Paste Special (Ctrl+Alt+V). */
	pasteSpecial?(): void;
	/** Where the Paste Options button is drawn; without it pastes are still tracked. */
	pasteOptions?: PasteOptionsButtonHost;
	/** Where the repeating section's plus button is drawn, and what it runs. */
	repeatingItems?: RepeatingItemButtonHost;
	/** Controller and collaboration plugins, in the order they apply. */
	extraPlugins: Plugin[];
	collaborationPlugins: Plugin[];
	yjs?: boolean;
	revisionIds?: ((kind: string) => string) | undefined;
	/** A collaboration room's comment threads; without it the document keeps its own. */
	commentThreads?: CommentThreadStore;
}

/** The main body editor's plugins: history, structure guards, style decorations, review and keys. */
export function bodyPlugins(host: BodyPluginHost): Plugin[] {
	return [
		...(host.yjs ? [] : [history(), othersChangesPlugin()]),
		// Comments are deleted with their text and copied with it, in the room's threads in Yjs.
		commentLifecyclePlugin(host.commentThreads),
		keyboardCaretPlugin(),
		...host.extraPlugins,
		...pastePlugins(host),
		noteNumberingPlugin(),
		sectionBreaksPlugin(() => host.locale()),
		fieldGuardPlugin(() => host.atomicFields?.() ?? false),
		...(host.fieldSelect ? [fieldSelectPlugin(host.fieldSelect)] : []),
		tableStructureGuardPlugin(),
		cellTextSelectionPlugin(),
		tableCellSelectionPlugin(),
		matchSelectionPlugin(),
		contentControlPlugin(() => host.contentLockAllowsFormatting?.() ?? false),
		contentControlViewPlugin(),
		...(host.repeatingItems ? [repeatingItemButtonPlugin(host.repeatingItems)] : []),
		formFieldGuardPlugin(() => host.model().protection),
		protectionPlugin(host),
		editableRegionViewPlugin(
			() => host.model().protection,
			() => host.protectionUser?.(),
			() => host.highlightEditableRegions?.() ?? true,
		),
		formFieldViewPlugin(() => host.model()),
		...(host.formFieldMacros
			? [formFieldMacrosPlugin(() => host.model().protection, host.formFieldMacros)]
			: []),
		symbolFontPlugin(),
		positionalTabInputPlugin(),
		autoCorrectPlugin(
			() => host.model(),
			() => host.autoCorrectOptions(),
		),
		reviewRunMarksPlugin(() => host.reviewDisplayMode()),
		tabStopsPlugin(() => host.model()),
		keymap({
			'Mod-Alt-f': () => (host.insertNote('footnote'), true),
			'Mod-Alt-d': () => (host.insertNote('endnote'), true),
		}),
		runStylesPlugin(
			() => host.model(),
			() => host.reviewDisplayMode(),
		),
		paragraphStylesPlugin(
			() => host.model(),
			() => host.reviewDisplayMode(),
			(partName, contentType) => host.pictureUrl?.(partName, contentType),
		),
		forcedTrackingPlugin(() => host.forceTrackChanges?.() ?? false),
		trackChangesPlugin(
			() => host.reviewAuthor(),
			() =>
				Boolean(host.model().trackChanges) ||
				forcesTrackChanges(host.model().protection) ||
				(host.forceTrackChanges?.() ?? false),
			host.revisionIds,
			() => host.forceTrackChanges?.() ?? false,
		),
		// After tracked changes, which redo a deletion as a revision that keeps the text.
		bookmarkAnchorsPlugin(),
		bookmarkMarksPlugin(),
		reviewDisplayPlugin(
			() => host.reviewDisplayMode(),
			() => host.reviewMarkup?.() ?? DEFAULT_REVIEW_MARKUP,
			() => host.model(),
		),
		editorKeymap(
			() => host.showSearch(),
			() => host.model(),
		),
		...host.collaborationPlugins,
	];
}
