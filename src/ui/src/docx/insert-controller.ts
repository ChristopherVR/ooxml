import { groupMemberPlugin } from './group-member-plugin';
import { pageAnchorPlugin } from './page-anchor-plugin';
import { openShapePicker } from './shape-picker';
import { closeRibbonPopover, openListPopover } from './ribbon-popover';
import { applyParagraphFormat } from './paragraph-format';
import { resolvedNodeTabStops } from './resolved-tab-stops';
import { createRuler, createVerticalRuler } from './ruler';
import { twips } from 'ooxml-core/units';
import { syncRuler, watchRulerSurface, type PrintedPageLookup } from './ruler-sync';
import { keymap } from 'prosemirror-keymap';
import { INSERT_LINK_BINDING } from './binding-labels';
import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type {
	ClockFieldDefaults,
	DocumentModel,
	GlossaryEntry,
	DrawingWrap,
	InlineImage,
	PendingMediaPart,
	DocxLoadLimits,
} from 'ooxml-core/docx';
import { applyCharacterStyle } from './character-style-picker';
import { createLinkDialog, type LinkDialog } from './link-dialog';
import type { PictureDialog } from './picture-dialog';
import { NodeSelection } from 'prosemirror-state';
import { followLinkAt } from './link-commands';
import { insertContentControl, type EditorField } from 'ooxml-core/docx/ui';
import { ShapeTool, shapeDrawPlugin } from './shape-draw';
import {
	setShapeFill,
	setShapeOutline,
	setShapeSize,
	setShapeWeight,
	setShapeWrap,
	type ShapeWrap,
} from './shape-commands';
import {
	insertPictures,
	newPicturePartName,
	PICTURE_TYPES,
	readBytes,
	stagePicture,
} from './picture-commands';
import { applyPictureBulletList } from './list-commands';
import {
	canReplaceSelected,
	cropPictureToAspectAt,
	selectedPicturePos,
	setPictureShapeAt,
	formatPictureAt,
	setPictureWrap,
} from './picture-format-commands';
import { pictureClipboardPlugin } from './picture-drop';
import { stageWordPictures, wordPicturesPlugin } from './word-pictures';
import { pastePayload } from './paste-options';
import { SmartArtSlot } from './smartart-slot';
import { EquationController } from './equation-controller';
import type { RibbonAction } from './ribbon';
import { translate, translateUiText, type EditorLocale } from './localization';
import type { WordFieldFileSource } from './included-files';
import type { InsertPickHost } from './insert-picks';
import { captureScreenshotFile } from '../form/display-clipping';
import { openOfficeAddIns } from '../ribbon/add-in-dialog';
import { syncInstalledRibbonTabs } from '../ribbon/add-in-tabs';
import { loadWordAddInSelection } from './add-in-selection-loader';
import { focusView } from './focus-view';
import type { PictureChangeHost } from './picture-change';
import type { PictureCompressHost } from './picture-compress';
import type { PictureLookHost } from './picture-look';
import type { PicturePreview } from './picture-preview';
import type { PrintedPages } from './print-picture-preview';
import type { PictureLookDialogHost } from './picture-look-dialog';
import { pictureCopyPlugin } from './picture-copy';
import { lazyDialog } from './lazy-dialog';
import type { FormatDialog } from './font-dialog';
import { editTo, recordIncomingModel } from './apply-model';
import { docToModel, modelToDoc } from './model-adapter';
import {
	galleryControlAt,
	paragraphIdAt,
	repeatingItemAt,
	selectedPictureControl,
} from './repeating-item-state';
import { fieldPlugins, selectedFields } from './field-commands';

export interface InsertControllerHost {
	view(): EditorView | undefined;
	model(): DocumentModel;
	/** The model with what a collaboration room changed, for a command that replaces blocks. */
	currentModel?(): DocumentModel;
	/** The model as the file was loaded, which knows the package it came from. */
	loadedModel?(): DocumentModel | undefined;
	/** The body's editor; `view` can be a header's, footer's or note's. */
	bodyView?(): EditorView | undefined;
	recordsChanges?(): boolean;
	/** `customization.forceTrackChanges`. */
	forcesTracking?(): boolean;
	/** Building blocks shared by every document, for a gallery content control. */
	sharedGlossary?(): readonly GlossaryEntry[];
	/** The editable content width in CSS pixels, used to fit inserted pictures. */
	contentWidth(): number;
	paper(): HTMLElement | undefined;
	toolbar(): HTMLElement | undefined;
	reportError(error: Error): void;
	/** Refreshes the ribbon and panes after a change that is not a document transaction. */
	refresh?(): void;
	/** Draws the Print Layout pages again after a view change, such as field codes shown. */
	relayout?(): void;
	/** The file's name as the host gave it, for FILENAME; undefined for an unnamed document. */
	fileName?(): string | undefined;
	/** The review author for USERNAME; undefined for the placeholder name. */
	userName?(): string | undefined;
	clockDefaults?(): ClockFieldDefaults | undefined;
	/** Opens the files that INCLUDETEXT and INCLUDEPICTURE name, when the application can. */
	fieldFileSource?(): WordFieldFileSource | undefined;
	/** The limits the element opens documents under. */
	loadLimits?(): DocxLoadLimits | undefined;
	/** Shared media hosts allocate immutable room-wide names and publish bytes before insertion. */
	newMediaPartName?(contentType: string): string;
	/** `customization.copyBetweenWindows`. */
	sharesCopies?(): boolean;
	/** Saves drawings of the document as it is now, in a document of their own (`editor-save.ts`). */
	drawingsWriter?(): (drawings: readonly InlineImage[]) => Promise<Uint8Array>;
	stageMedia?(partName: string, part: PendingMediaPart): void;
	/** The Print Layout pages, while they are what is on screen, for a picture's preview. */
	printedPages?(): PrintedPages | undefined;
	/** Where Print Layout drew a paragraph, while its pages are what is on screen, for the ruler. */
	printedPage?(): { pageOf: PrintedPageLookup; section?: number } | undefined;
	/** Applies margin changes dragged on the horizontal or vertical ruler to the current section. */
	applyMargins?(margins: {
		leftInches?: number;
		rightInches?: number;
		topInches?: number;
		bottomInches?: number;
	}): void;
	/** The bytes of a media part of the document, in this session or loaded (Compress Pictures). */
	mediaBytes?(partName: string): Uint8Array | undefined;
	/** The whole document, for a command that also reaches headers, footers, notes and text boxes. */
	stories?: NonNullable<PictureCompressHost['document']>;
}

/** The files of copied objects, loaded with the first copy of one. */
let objectCopy: typeof import('./object-copy') | undefined;
/** Crop's handles, loaded with the first Crop. */
let cropMode: typeof import('./drawing-overlays') | undefined;
const endCropMode = () => cropMode?.endCropMode();

/** Picture, link, character style and hidden-text commands shared by every editor instance. */
export class InsertController {
	readonly linkDialog: LinkDialog;
	readonly pictureDialog: PictureDialog;
	readonly pictureInput: HTMLInputElement;
	/** File chooser behind Picture Format > Change Picture > From a File. */
	readonly changeInput: HTMLInputElement;
	/** Picture Format > Compress Pictures, built on first use. */
	readonly compressDialog: FormatDialog;
	/** Picture Format > Picture Look and Remove Background, built on first use. */
	readonly lookDialog: FormatDialog;
	readonly removalDialog: FormatDialog;
	/** File chooser behind Bullets > Picture bullet. */
	readonly bulletInput: HTMLInputElement;
	/** Bytes for pictures inserted since the document was loaded; passed to save. */
	readonly pendingMedia = new Map<string, PendingMediaPart>();
	/** Stands for the open document, for what is copied from it. */
	private openDocument = {};
	/** The shape Insert > Shapes armed for the next drag on the page. */
	readonly shapeTool = new ShapeTool();
	/** Insert > SmartArt, SmartArt Design and the SmartArt text pane (loaded on first use). */
	readonly smartArt: SmartArtSlot;
	/** Insert New Equation (Alt+=), the Equation tab and the in-place equation editor. */
	readonly equations: EquationController;
	private locale: EditorLocale = 'en';
	private showHidden = false;
	private showMarks = false;
	private showGridlines = false;
	private showRuler = false;
	private unwatchRuler: (() => void) | undefined;
	private showBookmarks = false;
	/** File > Options > Enable Live Preview: gallery entries of a picture show on it at once. */
	livePreview = true;
	private preview: Promise<PicturePreview> | undefined;
	/** The entry the pointer is on; the module may still be loading when it leaves. */
	private previewed: RibbonAction | undefined;

	constructor(private readonly host: InsertControllerHost) {
		this.linkDialog = createLinkDialog({
			getView: () => host.view(),
			onError: (error) => host.reportError(error),
		});
		this.pictureDialog = lazyDialog(
			() =>
				import('./picture-dialog').then(({ createPictureDialog }) =>
					createPictureDialog(() => host.view()),
				),
			(error) => host.reportError(error),
		);
		this.pictureInput = document.createElement('input');
		this.pictureInput.type = 'file';
		this.pictureInput.accept = [...Object.keys(PICTURE_TYPES), 'image/svg+xml'].join(',');
		this.pictureInput.hidden = true;
		this.pictureInput.className = 'dve-picture-input';
		this.pictureInput.addEventListener('change', () => void this.insertSelectedPicture());
		this.compressDialog = lazyDialog(
			() =>
				import('./picture-compress-dialog').then(({ createPictureCompressDialog }) =>
					createPictureCompressDialog({
						view: () => host.view(),
						media: (partName) => host.mediaBytes?.(partName),
						newMediaPartName: (type) => (host.newMediaPartName ?? newPicturePartName)(type),
						stageMedia: (name, part) => host.stageMedia?.(name, part),
						pendingMedia: this.pendingMedia,
						refresh: () => host.refresh?.(),
						protection: () => this.host.model().protection,
						canEdit: () => Boolean(host.view()?.editable),
						...(host.stories && { document: host.stories }),
						locale: () => this.locale,
						restoreFocus: () => focusView(host.view()),
					}),
				),
			(error) => host.reportError(error),
		);
		const look = (load: (host: PictureLookDialogHost) => Promise<FormatDialog>) =>
			lazyDialog(
				() => load({ ...this.pictureLookHost(), restoreFocus: () => focusView(host.view()) }),
				(error) => host.reportError(error),
			);
		this.lookDialog = look((of) =>
			import('./picture-look-dialog').then((module) => module.createPictureLookDialog(of)),
		);
		this.removalDialog = look((of) =>
			import('./picture-removal-dialog').then((module) => module.createPictureRemovalDialog(of)),
		);
		this.changeInput = document.createElement('input');
		this.changeInput.type = 'file';
		this.changeInput.accept = 'image/png,image/jpeg,image/gif';
		this.changeInput.hidden = true;
		this.changeInput.className = 'dve-picture-change-input';
		this.changeInput.addEventListener('change', () => {
			const file = this.changeInput.files?.[0];
			this.changeInput.value = '';
			if (file) void this.changePicture(file);
		});
		this.bulletInput = document.createElement('input');
		this.bulletInput.type = 'file';
		this.bulletInput.accept = Object.keys(PICTURE_TYPES).join(',');
		this.bulletInput.hidden = true;
		this.bulletInput.className = 'dve-picture-bullet-input';
		this.bulletInput.addEventListener('change', () => void this.applySelectedPictureBullet());
		this.equations = new EquationController({
			view: () => host.view(),
			toolbar: () => host.toolbar(),
			reportError: (error) => host.reportError(error),
		});
		this.smartArt = new SmartArtSlot({
			view: () => host.view(),
			contentWidth: () => host.contentWidth(),
			stage: (partName, part) => {
				this.pendingMedia.set(partName, part);
				host.stageMedia?.(partName, part);
			},
			reportError: (error) => host.reportError(error),
			refresh: () => host.refresh?.(),
		});
	}

	/** Handles the actions this controller owns; returns false for everything else. */
	handle(action: RibbonAction): boolean {
		const view = this.host.view();
		const editable = Boolean(view?.editable);
		if (this.smartArt.handle(action)) return true;
		if (this.equations.handle(action)) return true;
		if (action.type === 'insertPicture') {
			if (editable) this.pictureInput.click();
		} else if (action.type === 'insertScreenshot') {
			if (view?.editable) void this.insertScreenshot(view, action.clip);
		} else if (action.type === 'openSymbolGallery') {
			if (view?.editable) this.pick((picks, host) => picks.insertSymbol(view, host));
		} else if (action.type === 'officeAddIns') {
			const toolbar = this.host.toolbar();
			const root = toolbar?.getRootNode();
			if (toolbar && root?.nodeType === 11) {
				void openOfficeAddIns(
					root as ShadowRoot,
					action.mode,
					(label) => translateUiText(toolbar, label),
					'word',
					this.locale,
					() => loadWordAddInSelection(() => this.host.view()),
					syncInstalledRibbonTabs,
				);
			}
		} else if (action.type === 'insertIcon') {
			if (view?.editable) this.pick((picks, host) => picks.insertIcon(view, host));
		} else if (action.type === 'insertLocalDrawing') {
			if (action.kind === 'object')
				this.pick((_picks, { view: asked }) => this.withObjects('insert', asked));
			else if (view?.editable)
				this.pick(async (_picks, { view: asked }) => {
					const { insertLocalDrawing } = await import('./insert-local-drawing');
					const host = { ...this.host, view: asked };
					await insertLocalDrawing(view, this.locale, host, this.pendingMedia);
				});
		} else if (action.type === 'openObject') {
			void this.withObjects('open', this.host.view);
		} else if (action.type === 'insertWordArt') {
			void this.openWordArt();
		} else if (action.type === 'pictureBullet') {
			if (editable) this.bulletInput.click();
		} else if (
			action.type === 'repeatingItem' ||
			(action.type === 'insertContentControl' &&
				(action.value === 'repeatingSection' || action.value === 'picture'))
		) {
			if (view?.editable) {
				const target = paragraphIdAt(view.state, view.state.selection.from);
				void import('./repeating-sections')
					.then((sections) =>
						action.type === 'repeatingItem'
							? sections.editRepeatingItem(view, this.sectionsHost(), action.key, target)
							: action.value === 'picture'
								? sections.insertPictureControl(view, this.sectionsHost())
								: sections.wrapInRepeatingSection(view, this.sectionsHost()),
					)
					.catch((error) => this.host.reportError(error));
			}
		} else if (action.type === 'controlPicture') {
			if (view?.editable && selectedPictureControl(view.state)) this.chooseReplacement(view);
		} else if (action.type === 'controlGallery') {
			if (view?.editable)
				void import('./gallery-control')
					.then((gallery) =>
						gallery.chooseBuildingBlock(view, {
							...this.sectionsHost(),
							sharedGlossary: () => this.host.sharedGlossary?.() ?? [],
							tools: { galleryControlAt, modelToDoc, focusView, openListPopover },
						}),
					)
					.catch((error) => this.host.reportError(error));
		} else if (action.type === 'insertContentControl') {
			const tr = view?.editable && insertContentControl(view.state, action.value);
			const before = view?.state.doc;
			if (view && tr) view.dispatch(tr.scrollIntoView());
			// No place for it, or the document's protection refused it.
			if (view?.editable && view.state.doc === before)
				void import('./protection-notice')
					.then(({ showProtectionNotice }) =>
						showProtectionNotice(
							view,
							translate(this.locale, 'A content control cannot be inserted here.'),
						),
					)
					.catch((error) => this.host.reportError(error));
			focusView(view);
		} else if (action.type === 'drawShape') {
			if (editable) this.shapeTool.arm(action.preset);
		} else if (action.type === 'shape') {
			if (view) this.runShapeAction(view, action);
			focusView(view);
		} else if (action.type === 'chart' && action.key !== 'format') {
			// The chart edits load with the chart engine, on the first edit of a selected chart.
			if (view)
				void import('./chart-commands').then(({ runChartAction }) => runChartAction(view, action));
			focusView(view);
		} else if (action.type === 'insertEquation') {
			// The same path as the Equation gallery: built up from the catalogue and selected.
			this.equations.handle({ type: 'equation', key: 'builtIn', value: action.id });
		} else if (action.type === 'link') {
			if (editable) this.linkDialog.open();
		} else if (action.type === 'formatPicture') {
			const selection = view?.state.selection;
			if (
				editable &&
				selection instanceof NodeSelection &&
				selection.node.type.name === 'image' &&
				!selection.node.attrs.payload
			)
				this.pictureDialog.open(selection.from);
		} else if (action.type === 'picture' && action.key === 'changePicture') {
			if (action.value === 'file') this.chooseReplacement(view);
			else void this.changePicture();
		} else if (
			action.type === 'picture' &&
			(action.key === 'compress' || action.key === 'look' || action.key === 'removeBackground')
		) {
			if (editable && view && selectedPicturePos(view.state) !== undefined)
				({
					compress: this.compressDialog,
					look: this.lookDialog,
					removeBackground: this.removalDialog,
				})[action.key].open();
		} else if (action.type === 'picture' && action.key === 'resetSize') {
			endCropMode();
			if (editable)
				void import('./picture-look')
					.then(({ resetPictureAndSize }) => resetPictureAndSize(this.pictureLookHost()))
					.catch((error) =>
						this.host.reportError(error instanceof Error ? error : new Error(String(error))),
					)
					.finally(() => focusView(view));
		} else if (action.type === 'picture') {
			const pos = view && selectedPicturePos(view.state);
			if (!view || !editable || pos === undefined) return true;
			if (action.key === 'crop') {
				// Crop toggles Word's crop handles; with no frame on screen it opens the crop fields.
				if (cropMode?.isCropping(pos)) endCropMode();
				else
					void this.startCropping(view, pos).catch((error) =>
						this.host.reportError(error instanceof Error ? error : new Error(String(error))),
					);
			} else if (action.key === 'cropToShape') {
				endCropMode();
				const anchor = this.host
					.toolbar()
					?.querySelector<HTMLElement>(
						'[data-localearialabel="Crop to Shape"], [aria-label="Crop to Shape"]',
					);
				if (anchor)
					openShapePicker(
						anchor,
						(preset) => {
							setPictureShapeAt(view, pos, preset);
							focusView(view);
						},
						closeRibbonPopover,
					);
			} else if (action.key === 'aspectRatio') {
				endCropMode();
				cropPictureToAspectAt(view, pos, action.value);
				focusView(view);
			} else if (action.key === 'format') {
				endCropMode();
				formatPictureAt(view, pos, action.edit);
				focusView(view);
			} else if (action.key === 'graphicsFill') {
				const node = view.state.doc.nodeAt(pos);
				if (node?.attrs.svgPartName)
					this.pick((picks, host) => picks.graphicsFill(view, pos, node, host));
			} else if (action.key === 'wrap') {
				setPictureWrap(view, action.value as DrawingWrap);
				focusView(view);
			}
		} else if (action.type === 'characterStyle') {
			if (view?.editable) applyCharacterStyle(view, action.value, this.host.model());
			focusView(view);
		} else if (action.type === 'showHidden') this.setShowHidden(!this.showHidden);
		else if (action.type === 'ruler') {
			this.showRuler = !this.showRuler;
			this.syncPaper();
		} else if (action.type === 'gridlines') {
			this.showGridlines = !this.showGridlines;
			this.syncPaper();
		} else if (action.type === 'showMarks') {
			this.showMarks = !this.showMarks;
			this.syncPaper();
		} else if (action.type === 'toc') {
			if (!view || !editable) return true;
			if (action.key === 'fields')
				void this.updateFields(view, action.selection ? selectedFields(view.state) : undefined);
			else
				import('./toc-commands')
					.then(({ runTocAction }) => {
						if (this.host.view() === view && view.editable)
							runTocAction(view, () => this.host.model(), action);
					})
					.catch((error) => this.host.reportError(error));
			focusView(view);
		} else return false;
		return true;
	}

	/** Copied pictures carry their image: for the editor and for the read-only views inside it. */
	pictureCopy(imported = false): Plugin {
		// The lists of imported content are not those of the document around it.
		const other = {};
		return pictureCopyPlugin({
			...this.pictureLookHost(),
			model: () => this.host.model(),
			source: () => (imported ? other : this.openDocument),
			imported,
			sharesCopies: () => this.host.sharesCopies?.() ?? false,
			drawingsWriter: () => (imported ? undefined : this.host.drawingsWriter?.()),
		});
	}

	/** A copied object or 3D model keeps its file, with code that loads with the first copy. */
	private objectCopy(): Plugin {
		return new Plugin({
			props: {
				transformCopied: (slice) => {
					let held = false;
					slice.content.descendants(({ attrs }) => void (held ||= !!attrs.payload));
					if (held)
						void import('./object-copy').then((loaded) =>
							(objectCopy = loaded).keepFiles(slice, this.openDocument, this.host),
						);
					return slice;
				},
				transformPasted: (slice) =>
					objectCopy?.withFiles(slice, this.openDocument, this.host, this.stage) ?? slice,
			},
		});
	}

	/** Ctrl+K opens the link dialog; Ctrl/Cmd+Click follows a link like Word. */
	plugins(): Plugin[] {
		return [
			shapeDrawPlugin(this.shapeTool),
			pageAnchorPlugin(),
			groupMemberPlugin(),
			...this.equations.plugins(),
			wordPicturesPlugin(this.host, this.pendingMedia, (view, html, text, fallback) => {
				const pictures = stageWordPictures(view, html, fallback) ?? [];
				pastePayload(view, { html, text, pictures }, 'source');
			}),
			this.objectCopy(),
			this.pictureCopy(),
			pictureClipboardPlugin(
				(view) => view === this.host.view(),
				(file) => this.insertPictureFile(file),
			),
			keymap({
				[INSERT_LINK_BINDING]: (_state, _dispatch, view) => {
					if (view?.editable) this.linkDialog.open();
					return true;
				},
			}),
			...fieldPlugins({
				update: (view, fields) => void this.updateFields(view, fields),
				relayout: () => this.host.relayout?.(),
			}),
		];
	}

	private runShapeAction(view: EditorView, action: Extract<RibbonAction, { type: 'shape' }>): void {
		const { key, value } = action;
		if (key === 'fill') setShapeFill(view, String(value));
		else if (key === 'outline') setShapeOutline(view, String(value));
		else if (key === 'weight') setShapeWeight(view, Number(value));
		else if (key === 'width') setShapeSize(view, Number(value) * 96, undefined);
		else if (key === 'height') setShapeSize(view, undefined, Number(value) * 96);
		else if (key === 'wrap') setShapeWrap(view, String(value) as ShapeWrap);
	}

	/** Update Field for `fields` of `view`, or for every field of the body. */
	async updateFields(view: EditorView, fields?: readonly EditorField[]): Promise<void> {
		const { doc } = view.state;
		// Offline the fields keep their results; the next command tries again.
		const loaded = await import('./body-fields').catch((error) => {
			this.host.reportError(error);
			return undefined;
		});
		if (!loaded) return;
		// `fields` are places in the document as it was when the command started.
		if (fields && view.state.doc !== doc) {
			this.host.reportError(new Error(translate(this.locale, 'fieldUpdate.changed')));
			return;
		}
		const source = this.host.fieldFileSource?.();
		const host = source
			? {
					...this.host,
					files: {
						...this.sectionsHost(),
						source,
						limits: this.host.loadLimits?.(),
						contentWidth: () => this.host.contentWidth(),
					},
				}
			: this.host;
		return loaded.updateBodyFields(view, host, this.locale, fields);
	}

	handleClick(view: EditorView, pos: number, event: MouseEvent): boolean {
		return (event.ctrlKey || event.metaKey) && followLinkAt(view, pos);
	}

	/** Media bytes for rendering: pictures inserted in this session first, then the loaded package. */
	media(partName: string, loaded?: ReadonlyMap<string, Uint8Array>): Uint8Array | undefined {
		return this.pendingMedia.get(partName)?.bytes ?? loaded?.get(partName);
	}

	private readonly stage = (name: string, part: PendingMediaPart): void => {
		this.host.stageMedia?.(name, part);
		this.pendingMedia.set(name, part);
	};

	/** Inserts an object, or opens the selected one, with code that loads on first use. */
	private async withObjects(
		command: 'insert' | 'open',
		current: InsertControllerHost['view'],
	): Promise<void> {
		const view = this.host.view();
		const source = this.openDocument;
		try {
			const { runObjectCommand } = await import('./embedded-object');
			const isOpen = () => this.openDocument === source;
			const host = { ...this.host, view: current, isOpen };
			await runObjectCommand(command, view, this.locale, host, this.stage);
		} catch (error) {
			this.host.reportError(error as Error);
		}
	}

	private async startCropping(view: EditorView, pos: number): Promise<void> {
		const node = view.state.doc.nodeAt(pos);
		cropMode ??= await import('./drawing-overlays');
		if (view.isDestroyed || view.state.doc.nodeAt(pos) !== node) return;
		if (!cropMode.startCropMode(view, pos, this.pagesOf(view)))
			this.pictureDialog.open(pos, 'crop');
	}

	/** The Print Layout pages that show what `view` edits: a header or note is edited over them. */
	private pagesOf(view: EditorView): HTMLElement | undefined {
		return view === this.host.bodyView?.() ? this.host.printedPages?.()?.element : undefined;
	}

	reset(): void {
		this.shapeTool.disarm();
		endCropMode();
		this.pendingMedia.clear();
		this.openDocument = {};
		this.smartArt.reset();
		this.equations.reset();
		if (this.linkDialog.isOpen) this.linkDialog.close();
		if (this.pictureDialog.isOpen) this.pictureDialog.close();
		this.compressDialog.close();
		this.lookDialog.close();
		this.removalDialog.close();
	}

	setLocale(locale: EditorLocale): void {
		this.locale = locale;
		this.linkDialog.setLocale(locale);
		this.pictureDialog.setLocale(locale);
		this.compressDialog.setLocale(locale);
		this.lookDialog.setLocale(locale);
		this.removalDialog.setLocale(locale);
		this.smartArt.setLocale(locale);
		this.equations.setLocale(locale);
		this.pictureInput.setAttribute('aria-label', translate(locale, 'Insert picture'));
		this.bulletInput.setAttribute('aria-label', translate(locale, 'Picture bullet...'));
	}

	/** Word's Show bookmarks (File > Options > Advanced): brackets around each bookmark. */
	get bookmarksShown(): boolean {
		return this.showBookmarks;
	}

	setShowBookmarks(show: boolean): void {
		this.showBookmarks = show;
		this.syncPaper();
	}

	/** Re-applies the hidden-text display state after the paper is rebuilt. */
	syncPaper(): void {
		const paper = this.host.paper();
		if (paper) {
			paper.toggleAttribute('data-show-hidden', this.showHidden);
			paper.toggleAttribute('data-show-marks', this.showMarks);
			paper.toggleAttribute('data-show-gridlines', this.showGridlines);
			paper.toggleAttribute('data-show-bookmarks', this.showBookmarks);
			this.syncRulerElement(paper);
		}
		this.host
			.toolbar()
			?.querySelector(
				'[aria-label="Show paragraph marks"], [data-localearialabel="Show paragraph marks"]',
			)
			?.setAttribute('aria-pressed', String(this.showMarks));
		this.host
			.toolbar()
			?.querySelector('[aria-label="Gridlines"], [data-localearialabel="Gridlines"]')
			?.setAttribute('aria-pressed', String(this.showGridlines));
		this.host
			.toolbar()
			?.querySelector('[aria-label="Show hidden text"], [data-localearialabel="Show hidden text"]')
			?.setAttribute('aria-pressed', String(this.showHidden));
	}

	/** The ruler sits above the page (and a vertical ruler beside Print Layout pages) while View > Ruler is on. */
	private syncRulerElement(paper: HTMLElement): void {
		const canvas = paper.parentElement;
		if (this.showRuler && canvas && !canvas.querySelector('.dve-ruler')) {
			canvas.insertBefore(
				createRuler((change) => this.applyRulerChange(change)),
				paper,
			);
			const vertical = createVerticalRuler((change) => this.applyVerticalRulerChange(change));
			vertical.hidden = true;
			canvas.insertBefore(vertical, paper);
			this.unwatchRuler?.();
			this.unwatchRuler = watchRulerSurface(canvas, () => this.syncRuler());
		} else if (!this.showRuler) {
			this.unwatchRuler?.();
			this.unwatchRuler = undefined;
			canvas?.querySelector('.dve-ruler')?.remove();
			canvas?.querySelector('.dve-vertical-ruler')?.remove();
		}
		const frame = this.host.toolbar()?.parentElement;
		const button = frame?.querySelector('[aria-label="Ruler"], [data-localearialabel="Ruler"]');
		button?.setAttribute('aria-pressed', String(this.showRuler));
		this.syncRuler();
	}

	/** Draws the ruler(s), if View has it on, over the page that holds the caret. */
	syncRuler(): void {
		const paper = this.host.paper();
		const ruler = paper?.parentElement?.querySelector<HTMLElement>('.dve-ruler');
		const verticalRuler =
			paper?.parentElement?.querySelector<HTMLElement>('.dve-vertical-ruler') ?? undefined;
		const view = this.host.view();
		if (!paper || !ruler || !view) return;
		syncRuler({
			ruler,
			verticalRuler,
			paper,
			view,
			model: this.host.model(),
			printed: this.host.printedPage?.(),
		});
	}

	private applyVerticalRulerChange(
		change: Parameters<NonNullable<Parameters<typeof createVerticalRuler>[0]>>[0],
	): void {
		if (change.marginTopInches !== undefined || change.marginBottomInches !== undefined) {
			this.host.applyMargins?.({
				...(change.marginTopInches !== undefined && { topInches: change.marginTopInches }),
				...(change.marginBottomInches !== undefined && { bottomInches: change.marginBottomInches }),
			});
		}
		this.syncRuler();
		focusView(this.host.view());
	}

	private applyRulerChange(
		change: Parameters<NonNullable<Parameters<typeof createRuler>[0]>>[0],
	): void {
		const view = this.host.view();
		const { marginLeftInches, marginRightInches, tabStop, ...paragraphChange } = change;
		if (marginLeftInches !== undefined || marginRightInches !== undefined) {
			this.host.applyMargins?.({
				...(marginLeftInches !== undefined && { leftInches: marginLeftInches }),
				...(marginRightInches !== undefined && { rightInches: marginRightInches }),
			});
		} else if (tabStop && view?.editable) {
			const { $from } = view.state.selection;
			if ($from.parent.isTextblock && $from.depth >= 1) {
				const stops = resolvedNodeTabStops($from.parent.attrs, this.host.model());
				if (stops[tabStop.index]) {
					const next = stops
						.map((stop, idx) =>
							idx === tabStop.index
								? { ...stop, posTwips: twips(Math.round(tabStop.positionInches * 1440)) }
								: stop,
						)
						.sort((a, b) => Number(a.posTwips) - Number(b.posTwips));
					view.dispatch(
						view.state.tr.setNodeMarkup($from.before($from.depth), undefined, {
							...$from.parent.attrs,
							tabStops: next,
						}),
					);
				}
			}
		} else if (view && Object.keys(paragraphChange).length) {
			applyParagraphFormat(view, paragraphChange);
		}
		this.syncRuler();
		focusView(view);
	}

	private setShowHidden(show: boolean): void {
		this.showHidden = show;
		this.syncPaper();
	}

	/** The last picker that was asked for: a double click opens one, however long the code loads. */
	private picks = 0;

	/** Runs a command of Insert > Symbol, Insert > Icons and the like with the code they share. */
	private pick(
		run: (picks: typeof import('./insert-picks'), host: InsertPickHost) => Promise<void>,
	): void {
		const asked = ++this.picks;
		const isLast = () => asked === this.picks;
		const host: InsertPickHost = {
			view: () => (isLast() ? this.host.view() : undefined),
			toolbar: () => this.host.toolbar(),
			theme: () => this.host.model().theme,
			locale: this.locale,
			insertFiles: (files) => this.insertPictureFiles(files),
		};
		import('./insert-picks')
			.then((picks) => (isLast() ? run(picks, host) : undefined))
			.catch((error) => this.host.reportError(error));
	}

	/** The WordArt dialog: for the selected WordArt, or for new one unless `edit`. */
	async openWordArt(edit = false): Promise<void> {
		const parent = this.host.toolbar();
		const view = this.host.view();
		if (!parent || !view?.editable) return;
		const { openWordArtDialog } = await import('./word-art-dialog');
		if (this.host.view() !== view) return;
		await openWordArtDialog({
			...{ parent, edit, locale: this.locale, document: this.host.model() },
			view: () => this.host.view(),
		});
	}

	private async insertScreenshot(view: EditorView, clip: boolean): Promise<void> {
		const parent = this.host.toolbar() ?? this.host.paper();
		if (!parent) return;
		const selection = view.state.selection;
		const t = (key: Parameters<typeof translate>[1]) => translate(this.locale, key);
		try {
			const file = await captureScreenshotFile(
				parent,
				t('Screenshot'),
				clip
					? {
							heading: t('Screen Clipping'),
							close: t('Close'),
							cancel: t('Cancel'),
							insert: t('Insert'),
							x: 'X',
							y: 'Y',
							width: t('Width'),
							height: t('Height'),
						}
					: undefined,
			);
			if (file && this.host.view() === view && view.editable && selection.eq(view.state.selection))
				await this.insertPictureFile(file);
		} catch (cause) {
			this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
		}
	}

	/** Asks for the file that replaces the selected picture, unless the picture may not change. */
	private chooseReplacement(view: EditorView | undefined): void {
		if (!view || canReplaceSelected(view.state)) return this.changeInput.click();
		void import('./picture-image-edit')
			.then((edit) => edit.showRefusal(view, this.host.model().protection, this.locale))
			.catch((error) => this.host.reportError(error));
	}

	/** Shows on the selected picture what `action` would do, or the picture itself without one. */
	previewPicture(action: RibbonAction | undefined): void {
		this.previewed = action;
		if (!action && !this.preview) return;
		this.preview ??= import('./picture-preview').then((module) =>
			module.createPicturePreview(this.pictureLookHost()),
		);
		this.preview.then(
			(preview) => {
				if (this.previewed !== action) return;
				if (action?.type === 'picture' && action.key === 'format')
					preview.show({ edits: [action.edit] });
				else preview.end();
			},
			// Tried again on the next entry; choosing one works without a preview.
			() => (this.preview = undefined),
		);
	}

	/** Change Picture to `file`, or to the picture on the clipboard. */
	private async changePicture(file?: File): Promise<void> {
		// The picture selected now: the selection can move while the command loads.
		const chosen = this.host.view()?.state;
		try {
			const command = await import('./picture-change');
			const host = this.pictureChangeHost();
			await (file
				? command.changePicture(host, file, chosen)
				: command.changePictureFromClipboard(host, chosen));
		} catch (cause) {
			this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
		}
	}

	private pictureLookHost(): PictureLookHost {
		return {
			...this.pictureChangeHost(),
			media: (partName) => this.host.mediaBytes?.(partName),
			livePreview: () => this.livePreview,
			printedPages: () => this.host.printedPages?.(),
		};
	}

	private pictureChangeHost(): PictureChangeHost {
		return {
			view: () => this.host.view(),
			locale: () => this.locale,
			protection: () => this.host.model().protection,
			newMediaPartName: (type) => (this.host.newMediaPartName ?? newPicturePartName)(type),
			stageMedia: (name, part) => this.host.stageMedia?.(name, part),
			pendingMedia: this.pendingMedia,
			reportError: (error) => this.host.reportError(error),
			refresh: () => this.host.refresh?.(),
		};
	}

	/** What the lazily loaded repeating section and picture control commands need. */
	private sectionsHost() {
		const { host } = this;
		return {
			model: () => host.currentModel?.() ?? host.model(),
			liveModel: () => host.model(),
			reportError: (error: Error) => host.reportError(error),
			loadedModel: () => host.loadedModel?.(),
			bodyView: () => host.bodyView?.(),
			recordsChanges: () => host.recordsChanges?.() ?? false,
			forcesTracking: () => host.forcesTracking?.() ?? false,
			newMediaPartName: (contentType: string) =>
				(host.newMediaPartName ?? newPicturePartName)(contentType),
			stage: (partName: string, part: PendingMediaPart) => {
				host.stageMedia?.(partName, part);
				this.pendingMedia.set(partName, part);
			},
			locale: this.locale,
			tools: {
				editTo,
				recordIncomingModel,
				docToModel,
				modelToDoc,
				focusView,
				repeatingItemAt,
				paragraphIdAt,
			},
		};
	}

	private async insertSelectedPicture(): Promise<void> {
		const file = this.pictureInput.files?.[0];
		this.pictureInput.value = '';
		if (file) await this.insertPictureFile(file);
	}

	private async applySelectedPictureBullet(): Promise<void> {
		const file = this.bulletInput.files?.[0];
		this.bulletInput.value = '';
		if (file) await this.applyPictureBulletFile(file);
	}

	/** Stages `file` as a new picture bullet and starts a list that uses it. */
	async applyPictureBulletFile(file: File): Promise<boolean> {
		const view = this.host.view();
		if (!view?.editable) return false;
		try {
			const contentType = file.type.toLowerCase();
			if (!PICTURE_TYPES[contentType])
				throw new Error('Choose a PNG, JPEG, GIF or BMP picture for a picture bullet.');
			const bytes = await readBytes(file);
			if (this.host.view() !== view || !view.editable) return false;
			const partName = (this.host.newMediaPartName ?? newPicturePartName)(contentType);
			const part = { bytes, contentType };
			this.host.stageMedia?.(partName, part);
			this.pendingMedia.set(partName, part);
			applyPictureBulletList(view, this.host.model(), { partName, contentType });
			this.host.refresh?.();
			focusView(view);
			return true;
		} catch (cause) {
			this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
			return false;
		}
	}

	/** Stages `file` and inserts it at the selection; false when it could not be inserted. */
	insertPictureFile(file: File): Promise<boolean> {
		return this.insertPictureFiles([file]);
	}

	private async insertPictureFiles(files: readonly File[]): Promise<boolean> {
		const view = this.host.view();
		if (!view?.editable || !files.length) return false;
		const { doc, selection } = view.state;
		try {
			const staged = await Promise.all(
				files.map((file) =>
					stagePicture(file, this.host.contentWidth(), this.host.newMediaPartName),
				),
			);
			if (
				this.host.view() !== view ||
				view.isDestroyed ||
				!view.editable ||
				view.state.doc !== doc ||
				!selection.eq(view.state.selection)
			)
				return false;
			for (const { image, media, svg } of staged) {
				this.host.stageMedia?.(image.partName, media);
				this.pendingMedia.set(image.partName, media);
				if (svg && image.svgPartName) {
					this.host.stageMedia?.(image.svgPartName, svg);
					this.pendingMedia.set(image.svgPartName, svg);
				}
			}
			const inserted = insertPictures(
				view,
				staged.map(({ image }) => image),
			);
			focusView(view);
			return inserted;
		} catch (cause) {
			this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
			return false;
		}
	}
}
