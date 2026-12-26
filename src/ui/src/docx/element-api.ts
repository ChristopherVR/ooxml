import {
	type CloudFileProvider,
	type CloudOpenedFile,
	type DocumentStorage,
} from 'ooxml-core/embedding';
import type { RibbonAddInTab } from '../ribbon/add-in-tabs';
import { applyRibbonAddIns } from './editor-shell';
import type { CollabSession } from 'ooxml-core/collab/light';
import type { WordYjsOptions } from 'ooxml-core/docx/ui';
import { joinYjs } from './collaboration-room';
import type { DocxCollaborationState } from './collaboration-types';
import { yjsPresenceProfile } from './presence-profile';
import { saveEditorModel } from './editor-save';
import { protectWordCopy } from './protected-copies';
import type { EditorCore } from './editor-core';
import { modelToSave } from './current-model';
import type { EditorPdfOptions } from './pdf/editor-pdf';
import type { DocxPdfResult } from 'ooxml-core/docx/pdf-export';
import { reflectAttribute } from './editor-attributes';
import { downloadBytes, savedWordFileName, wordBlob, wordCopyName } from './file-commands';
import {
	normalizeRibbonActions,
	type RibbonActionId,
	type RibbonActionInput,
} from 'ooxml-core/docx/ui';
import { macrosIdle, writeBetweenMacros } from '../vba/session/turns';
import { emit } from './events';
import { focusText, selectionRangeOf, textSelection, type DocxTextRange } from './text-focus';
import { revealTarget } from './reveal';
import type {
	DocxDecoration,
	DocxFieldShading,
	DocxRevealTarget,
	DocxSelectionRange,
} from 'ooxml-core/docx/ui';
import { applyViewOptions } from './view-options';
import type { WordCustomization } from './customization';
import { setWordCustomization } from './customization-apply';
import { wordToolbarProps, type WordToolbarProps } from './building-blocks';
import {
	wordNavigationProps,
	wordStatusProps,
	type WordNavigationProps,
	type WordStatusProps,
} from './building-blocks-status';
import type { SurfaceHostActions } from './building-blocks-actions';
import type { GoogleFontsOption } from 'ooxml-core/text';
import { refreshDocxWebfonts } from './docx-webfonts';
import type { HostFontsOption } from '../fonts/host-fonts';
import type { ClockFieldDefaults, DocxLoadLimits } from 'ooxml-core/docx';
import type { ReadAloudOptions } from './read-aloud-session';
import type { MailMergeDataSource } from 'ooxml-core/docx/mail-merge';
import type { MailMergeEmailProvider } from './mailings/email-provider';

const HTMLElementBase: typeof HTMLElement =
	typeof HTMLElement === 'undefined' ? (class {} as typeof HTMLElement) : HTMLElement;

/**
 * Save, collaboration, dirty-tracking and UI-customisation surface of `<docx-editor>`.
 * the shared `EditorCore`, so the element class stays a thin lifecycle facade.
 */
export abstract class DocxEditorApi extends HTMLElementBase {
	/** Package limits for subsequent DOCX loads. Omitted fields use the core defaults. */
	limits: DocxLoadLimits | undefined = undefined;

	/** Optional recipient provider, called only when selected from Mailings. */
	get mailMergeDataSource(): MailMergeDataSource | undefined {
		return this.core.mailMergeDataSource;
	}
	set mailMergeDataSource(source: MailMergeDataSource | undefined) {
		this.core.mailMergeDataSource = source;
	}
	/** Delivers a confirmed email merge. Set false to disable both delivery and local drafts. */
	get emailProvider(): MailMergeEmailProvider | false | undefined {
		return this.core.emailProvider;
	}
	set emailProvider(provider: MailMergeEmailProvider | false | undefined) {
		this.core.emailProvider = provider;
	}
	/** Choose before connecting. This mode mounts only the document and its editing surface. */
	get surfaceOnly(): boolean {
		return this.core.surfaceOnly;
	}
	set surfaceOnly(value: boolean) {
		if (this.core.shell.paper && value !== this.core.surfaceOnly)
			throw new Error('Choose surfaceOnly before mounting the editor.');
		this.core.surfaceOnly = Boolean(value);
	}
	getToolbarProps(): WordToolbarProps {
		return wordToolbarProps(this.core);
	}
	/** Page, view mode and navigation callbacks for custom page controls. */
	getNavigationProps(): WordNavigationProps {
		return wordNavigationProps(this.core);
	}
	/** Word count and zoom for custom status controls. */
	getStatusProps(): WordStatusProps {
		return wordStatusProps(this.core);
	}
	/**
	 * Host-owned dialogs for surface mode: `onOpenHyperlinkDialog`, `onOpenFindReplace` and
	 * `onOpenImagePicker`. A workflow without its callback is reported as not enabled.
	 */
	get surfaceActions(): SurfaceHostActions {
		return this.core.surfaceActions;
	}
	set surfaceActions(value: SurfaceHostActions) {
		this.core.surfaceActions = { ...value };
		if (this.core.view) this.core.refreshControls();
	}
	/**
	 * Host-owned storage. When set, File > Save and Save As hand the saved bytes to
	 * `storage.save()` instead of downloading them, and File > Open asks `storage.open()` (when it
	 * has one) instead of showing the file picker. The cancelable `file-command` event still fires
	 * first; a host that prevents it handles the command itself.
	 */
	get storage(): DocumentStorage | undefined {
		return this.core.storage;
	}
	set storage(value: DocumentStorage | null | undefined) {
		this.core.storage = value ?? undefined;
		this.core.live?.sync();
	}
	/**
	 * Cloud places for File > Open (OneDrive and the like). When non-empty, Open lists "This
	 * device" and one place per provider. A file opened from a place loads like any other, locks
	 * the editor when the provider says it cannot be edited, and saves through the file's own
	 * storage (not `storage`) until another document loads. Opening from a place does not fire
	 * `file-command`: the host chose the providers.
	 */
	get fileProviders(): readonly CloudFileProvider[] {
		return this.core.fileProviders;
	}
	set fileProviders(value: readonly CloudFileProvider[] | null | undefined) {
		const next = value ?? [];
		const current = this.core.fileProviders;
		if (next.length === current.length && next.every((p, i) => p === current[i])) return;
		this.core.fileProviders = [...next];
		this.core.shell.chrome?.backstage.relocalize();
	}
	/**
	 * Webfonts for the document fonts the reader has neither installed nor embedded. Unset (the
	 * default): the reader decides in File > Options > Trust Center (off until turned on; when on,
	 * Google Fonts). `false`: off, nothing is requested. A set value locks that toggle, which then
	 * shows it read-only. `{ baseUrl }`: such a family that the Google
	 * Fonts catalogue serves, or its metric-compatible clone (Calibri as Carlito), is requested from
	 * that CSS2 endpoint (`https://fonts.googleapis.com/css2`, or a self-hosted mirror) with only
	 * the family names, and `load` waits briefly (150 ms) for the faces before showing the document. An
	 * invalid `baseUrl` warns and stays off. Read when a document loads; changing it re-requests
	 * for the document on screen.
	 */
	get googleFonts(): GoogleFontsOption | undefined {
		return this.core.webfonts.option;
	}
	set googleFonts(value: GoogleFontsOption | undefined) {
		this.core.webfonts.option = value;
		if (this.core.view) void refreshDocxWebfonts(this.core);
	}
	/**
	 * Font files the host supplies, as `exportDocxPdf` takes them (`{ family, data, bold?, italic? }`
	 * with TrueType, OpenType or WOFF bytes), ready `FontFace` objects, or `{ family, src }` URLs
	 * the host serves. They are added to the page's fonts before a document loaded with `load` is
	 * first laid out, every view measures and draws with them, and the PDF export embeds the
	 * TrueType ones, so the editor and the export break lines the same way. Changing the list
	 * removes the faces it no longer names and lays the document out again once the new ones have
	 * loaded; a new array with the same entries changes nothing. Faces this editor added are
	 * removed when it leaves the page. Nothing is fetched except a URL the host names.
	 */
	get fonts(): HostFontsOption {
		return this.core.fontsOption;
	}
	set fonts(value: HostFontsOption) {
		this.core.fontsOption = value ?? undefined;
		void this.core.hostFonts.set(value);
	}
	/** Host date and time pictures for fields without an explicit picture. */
	get clockDefaults(): ClockFieldDefaults | undefined {
		return this.core.clockDefaults;
	}
	set clockDefaults(value: ClockFieldDefaults | undefined) {
		const previous = this.core.clockDefaults;
		if (
			previous?.date === value?.date &&
			previous?.time === value?.time &&
			previous?.language === value?.language
		)
			return;
		this.core.clockDefaults = value && { ...value };
		this.core.pages.relayout();
	}
	get loading(): boolean {
		return this.core.loading;
	}
	/** Selection and formatting updates, including changes which do not dirty the document. */
	subscribeEditorState(listener: () => void): () => void {
		this.addEventListener('editor-state-change', listener);
		return () => this.removeEventListener('editor-state-change', listener);
	}
	protected abstract readonly core: EditorCore;
	abstract fileName: string;
	abstract reviewAuthor: string;

	/** Join a synchronized Yjs room after loading its matching source package. */
	startYjsCollaboration(session: CollabSession, options: WordYjsOptions): void {
		joinYjs(this.core, session, options);
	}

	/** Who is in the room, and whether it is synced; the off state when not sharing. */
	get collaborationState(): DocxCollaborationState {
		return this.core.room.state();
	}

	reconnectCollaboration(): void {
		const { core } = this;
		const session = core.collab.yjs?.session ?? core.room.pendingSession;
		if (!session) throw new Error('No Yjs collaboration session.');
		session.reconnect();
	}

	resyncCollaboration(): boolean {
		return this.core.collab.yjs?.resync() ?? false;
	}

	publishPresence(profile: { name: string; color: string }) {
		if (this.core.collab.yjs) {
			const validated = yjsPresenceProfile(profile);
			this.reviewAuthor = validated.name;
			this.core.collab.yjs.session.awareness.setLocalStateField('user', validated);
			return null;
		}
		if (!this.core.collab.presence)
			throw new Error('Start collaboration before publishing presence.');
		this.reviewAuthor = profile.name || this.reviewAuthor;
		return this.core.collab.presence.publish(profile);
	}
	receivePresence(message: unknown) {
		if (!this.core.collab.presence)
			throw new Error('Start collaboration before receiving presence.');
		return this.core.collab.presence.receive(message);
	}
	leavePresence() {
		this.core.collab.yjs?.session.awareness.setLocalStateField('cursor', null);
		return this.core.collab.presence?.leave() ?? null;
	}

	/**
	 * Makes each body field one unit, as a field whose result must not change: a click in it selects
	 * the whole field, typing never edits its result, and Backspace or Delete removes it whole (the
	 * first press beside it selects it). Default false. `field-select` reports the field either way.
	 */
	get atomicFields(): boolean {
		return this.core.atomicFields;
	}
	set atomicFields(value: boolean) {
		this.core.atomicFields = Boolean(value);
	}

	/**
	 * Lets character formatting be added or removed inside a `contentLocked` or `sdtContentLocked`
	 * content control, on its text and on the fields, note references and pictures it holds: bold,
	 * italic, underline, colour, highlight, font, size, character style and the other Font dialog
	 * effects (small caps, double strikethrough), except hidden text, which stays refused so a locked
	 * value cannot be made to disappear. Typing, deleting, splitting a paragraph and paragraph
	 * properties stay refused. An opt-in departure from the lock, which otherwise refuses every change
	 * to what the control holds. Default false.
	 */
	get contentLockAllowsFormatting(): boolean {
		return this.core.contentLockAllowsFormatting;
	}
	set contentLockAllowsFormatting(value: boolean) {
		this.core.contentLockAllowsFormatting = Boolean(value);
	}

	/**
	 * Shades, in Print Layout, the text of every body content control the reader can type in: no
	 * lock or `sdtLocked`, and not inside a `contentLocked` or `sdtContentLocked` control. Not shown
	 * when the editor is read-only or Restrict Editing allows only reading or comments. The colour
	 * is `--dve-editable-control`. Default false.
	 */
	get highlightEditableControls(): boolean {
		return this.core.highlightEditableControls;
	}
	set highlightEditableControls(value: boolean) {
		this.core.highlightEditableControls = Boolean(value);
		this.core.shell.printEditing?.refresh();
	}

	/**
	 * Word's Field shading option, for display only: in Print Layout, shades each body field from
	 * its start to its end (a nested field with the field holding it), `'always'` or only for the
	 * fields the selection touches (`'selected'`). Never printed, exported or saved. The colour is
	 * `--dve-field-shading`. Default `'never'`.
	 */
	get fieldShading(): DocxFieldShading {
		return this.core.fieldShading;
	}
	set fieldShading(value: DocxFieldShading) {
		this.core.fieldShading = value === 'always' || value === 'selected' ? value : 'never';
		this.core.shell.printEditing?.refresh();
	}

	/**
	 * Classes for a host's targets, for display only: in Print Layout, the text of each target (as
	 * `reveal()` names it: a field, a content control, a paragraph) is covered by one box per line,
	 * or with `box: 'block'` by one box over all its lines, edge to edge of the text area. The boxes
	 * carry the class `className`, also exposed as a CSS part, so the page can style them with
	 * `docx-editor::part(<className>)`. Follows the edits; a target the document no longer holds is
	 * skipped. Never printed, exported or saved. Default none.
	 */
	get decorations(): readonly DocxDecoration[] {
		return this.core.decorations;
	}
	set decorations(value: readonly DocxDecoration[]) {
		this.core.decorations = Array.isArray(value) ? [...value] : [];
		this.core.shell.printEditing?.refresh();
	}

	/** Shows the left rail of page thumbnails. Needs Print Layout; reflected to `show-thumbnails`. */
	get showThumbnails(): boolean {
		return this.core.viewOptions.showThumbnails;
	}
	set showThumbnails(value: boolean) {
		const next = Boolean(value);
		if (next !== this.core.viewOptions.showThumbnails) {
			this.core.viewOptions.showThumbnails = next;
			applyViewOptions(this.core);
		}
		reflectAttribute(this, 'show-thumbnails', this.showThumbnails);
	}

	/**
	 * Read Aloud options. `stopOnEdit` (default false) also stops playback when the document is
	 * edited; replacing or reloading the document and unmounting always stop it.
	 */
	get readAloud(): ReadAloudOptions | null {
		return this.core.viewOptions.readAloud;
	}
	set readAloud(value: ReadAloudOptions | null | undefined) {
		this.core.viewOptions.readAloud = value ? { ...value } : null;
	}

	/**
	 * Tabs a host adds after Word's own, as an Office add-in does. Each command runs its `run`
	 * callback and dispatches `office-ribbon-add-in` (`{ tab, command }`) from the editor.
	 */
	get ribbonAddIns(): readonly RibbonAddInTab[] {
		return this.core.ribbonAddIns;
	}
	set ribbonAddIns(value: readonly RibbonAddInTab[]) {
		this.core.ribbonAddIns = value ?? [];
		applyRibbonAddIns(this.core);
	}

	/** Hides the ribbon (the title bar and status bar stay). Default true; `show-toolbar="false"`. */
	get showToolbar(): boolean {
		return this.core.viewOptions.showToolbar;
	}
	set showToolbar(value: boolean) {
		const next = Boolean(value);
		if (next !== this.core.viewOptions.showToolbar) {
			this.core.viewOptions.showToolbar = next;
			applyViewOptions(this.core);
		}
		reflectAttribute(this, 'show-toolbar', this.showToolbar);
	}

	/**
	 * Ribbon controls to hide, by stable id (`RIBBON_ACTION_IDS`, e.g. `'bold'`). Unknown ids are
	 * ignored. The old English labels (`'Bold'`) are still accepted for one release: they are mapped
	 * to ids and reported through a `document-warning` event. Reading returns ids only.
	 */
	get hiddenActions(): readonly RibbonActionId[] {
		return this.core.viewOptions.hiddenActions;
	}
	set hiddenActions(value: readonly RibbonActionInput[]) {
		const { ids: next, legacy } = normalizeRibbonActions(Array.isArray(value) ? value : []);
		if (legacy.length > 0)
			emit(
				this,
				'document-warning',
				`hiddenActions: English labels (${legacy.map((label) => `'${label}'`).join(', ')}) are deprecated and will be removed in the next release; use the stable ids from RIBBON_ACTION_IDS.`,
			);
		const current = this.core.viewOptions.hiddenActions;
		if (next.length === current.length && next.every((id, index) => id === current[index])) return;
		this.core.viewOptions.hiddenActions = next;
		applyViewOptions(this.core);
	}

	/**
	 * The host customisation (`WordCustomization`): `capabilities` (removing every UI path to
	 * what is switched off), `ribbon.hiddenTabs` (native tabs to remove, `file` taking the
	 * backstage with it), `backstage.extraPages` (host File tab pages) and
	 * `contextMenu.extraCommands` (host context-menu commands). The object is applied when its
	 * identity changes, so keep it stable; `null` restores the defaults.
	 */
	get customization(): WordCustomization | null {
		return this.core.viewOptions.customizationInput;
	}
	set customization(value: WordCustomization | null | undefined) {
		setWordCustomization(this.core, value ?? null);
	}

	/** True after an edit until the document is saved through File > Save, `download()`, loaded or `markClean()`. */
	get dirty(): boolean {
		return this.core.dirtyState.dirty;
	}

	/**
	 * Opens a file a host got from a `CloudFileProvider` (its own picker or a start page), exactly as
	 * File > Open > OneDrive does: the file's name, read-only when `file.canEdit` is false, and Save
	 * routed to `file.storage` until another document loads. Unsaved changes are asked about first;
	 * `load()` never asks. A load failure is reported through `document-error`. Does nothing when the
	 * host removed the Open command.
	 */
	async openCloudFile(file: CloudOpenedFile): Promise<void> {
		await this.core.shell.chrome?.openCloudFile(file);
	}

	/**
	 * Turns AutoSave and live changes of the open file on or off, as the switch in the title bar
	 * does. They are on for each file opened from a storage that has `live` (`DocumentStorage`), and
	 * `live-status` reports them. Without such a file this does nothing.
	 */
	setLiveEnabled(isEnabled: boolean): void {
		this.core.live?.setEnabled(Boolean(isEnabled));
	}

	/** The body text selection, or null before a document is shown; `focusText` puts it back. */
	getTextSelection(): DocxTextRange | null {
		return textSelection(this.core);
	}

	/**
	 * The body selection as the automation tools address text (`splitDocxRun`, `insertDocxField`,
	 * `wrapDocxContentControl`, `findDocxText`): paragraph ids and run indexes as loading the file
	 * `saveBytes()` writes gives them, offsets in the run's text. Null before a document is shown or
	 * when an end is not in a body paragraph (a selection of table cells); headers, footers and notes
	 * are not reached, the body keeping its own selection while one of them is edited.
	 */
	getSelectionRange(): DocxSelectionRange | null {
		return selectionRangeOf(this.core);
	}

	/** Focuses the body text, with the selection at `range` (clamped to the document) when given. */
	focusText(range?: DocxTextRange | null): void {
		focusText(this.core, range);
	}

	/**
	 * Scrolls to a field (`{ fieldInstanceId }`, simple or complex), a content control
	 * (`{ contentControlId }`, or `{ contentControlTag }` for the first with that tag) or a paragraph
	 * (`{ paragraphId }`) in the body, and in Print Layout highlights it for a moment. Changes
	 * neither the document nor the selection. False when the document has no such target.
	 */
	reveal(target: DocxRevealTarget): boolean {
		return revealTarget(this.core, target);
	}

	/** Declares the current content saved, for hosts that persist the result of `save()` themselves. */
	markClean(): void {
		this.core.recovery?.saved();
		this.core.dirtyState.set(false);
		this.core.shell.chrome?.setSaveState('saved');
	}

	/**
	 * Serialized document bytes: the loaded package's own writer, else a fresh DOCX from the model.
	 * Pass `copy: true` for bytes that do not replace the user's file (an export): what a
	 * `document-warning` said about them is said again when the file itself is saved.
	 */
	saveBytes(options?: { copy?: boolean | undefined }): Promise<Uint8Array> {
		return this.serializeDocument(false, options?.copy ? 'copy' : undefined);
	}

	/** The document between two macros: one that runs may have written only half of its changes. */
	protected serializeDocument(
		recovery: boolean,
		kind?: 'document' | 'template' | 'doc' | 'copy',
	): Promise<Uint8Array> {
		const { core } = this;
		const generation = core.fileGeneration;
		return writeBetweenMacros(
			core.vba,
			() => this.#serialize(recovery, kind),
			() => {
				if (generation !== core.fileGeneration)
					throw new Error('The document changed during save.');
			},
		);
	}

	async #serialize(
		recovery: boolean,
		kind: 'document' | 'template' | 'doc' | 'copy' | undefined,
	): Promise<Uint8Array> {
		const { core } = this;
		const pending = core.pendingWordDesign;
		if (pending) {
			const generation = core.fileGeneration;
			await pending;
			if (generation !== core.fileGeneration) throw new Error('The document changed during save.');
		}
		const loaded = core.loaded;
		const requireCurrent = core.vba.saveCheckpoint();
		const [output, copy] = kind === 'copy' ? [undefined, true] : [kind, recovery || !!kind];
		const { drawings } = core.collab;
		const saved = saveEditorModel(core, modelToSave(core), output, copy);
		try {
			// The binary copy keeps the source project in its original storage.
			// Only WordprocessingML bytes can go through the package VBA editor.
			const packageBytes = kind === 'doc' ? await saved : await core.vba.save(saved, recovery);
			const bytes =
				kind !== 'doc' && loaded?.encryptedSource
					? await protectWordCopy(loaded, packageBytes)
					: packageBytes;
			requireCurrent();
			if (core.loaded !== loaded) throw new Error('The document changed during save.');
			return bytes;
		} catch (error) {
			drawings?.notSaved();
			throw error;
		}
	}

	/** Hosts must keep the original when the writer cannot carry its VBA project. */
	get requiresMacroCopy(): boolean {
		return this.core.requiresMacroCopy;
	}

	get requiresSignatureCopy(): boolean {
		return this.core.requiresSignatureCopy;
	}

	get requiresConversionCopy(): boolean {
		return !!this.core.loaded?.requiresConversionCopy;
	}

	get requiresRecoveryCopy(): boolean {
		return !!this.core.recovery?.requiresCopy;
	}

	get macroSaveExtension(): string | undefined {
		return (
			this.core.vba.savedExtension ??
			(this.core.loaded?.encryptedSource ? this.core.wordExtension : undefined)
		);
	}

	/** The saved document as a Blob. Does not change `dirty`; call `markClean()` after persisting it. */
	async save(): Promise<Blob> {
		const bytes = await this.saveBytes();
		return wordBlob(bytes, await savedWordFileName(this.fileName, bytes));
	}

	/**
	 * The document as a PDF with real text and vector graphics, paginated as Print Layout shows it
	 * (Word's Save As PDF), without a dialog. The report lists what was approximated or left out.
	 */
	async exportPdf(options?: EditorPdfOptions): Promise<DocxPdfResult> {
		// Loaded on first use: the PDF writer stays out of the editor's start-up code.
		const { editorPdf } = await import('./pdf/editor-pdf');
		await this.core.updateFieldsBeforePrint();
		return editorPdf(this.core, options);
	}

	/** Saves and starts a browser download, then marks the document clean. */
	async download(fileName?: string): Promise<void> {
		const name = fileName || this.fileName;
		const source = this.fileName;
		const copyOnly =
			this.requiresMacroCopy ||
			this.requiresSignatureCopy ||
			this.requiresRecoveryCopy ||
			this.requiresConversionCopy;
		const generation = this.core.fileGeneration;
		let edited = false;
		const changed = () => (edited = true);
		// What a macro that runs still writes is in the saved bytes.
		const running = macrosIdle(this.core.vba);
		if (running) await running;
		this.addEventListener('document-change', changed);
		try {
			const bytes = await this.saveBytes();
			const target = await savedWordFileName(
				/\.[^./\\]+$/.test(name) ? name : `${name}.docx`,
				bytes,
			);
			if (generation !== this.core.fileGeneration) return;
			downloadBytes(bytes, copyOnly ? wordCopyName(target, source) : target);
			if (!edited && !copyOnly) this.markClean();
		} finally {
			this.removeEventListener('document-change', changed);
		}
	}
}
