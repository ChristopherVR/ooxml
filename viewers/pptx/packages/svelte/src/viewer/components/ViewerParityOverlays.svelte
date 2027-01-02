<script lang="ts">
	import { createSlidePackageClipboard } from 'ooxml-ui/pptx';
	import {
		isCopyAllowed,
		resolveAuthoredCustomShowId,
		shouldShowAutosaveRecoveryPrompt,
		updateSlide,
	} from 'ooxml-ui/pptx';
	import type {
		CanvasSize,
		NotesPageViewState,
		ThemeCatalogEntry,
		ToolbarActionId,
	} from 'ooxml-ui/pptx';
	import type { LocaleCatalogEntry } from 'ooxml-ui/pptx/i18n';
	import type { PptxSlide, TextSegment } from 'pptx-viewer-core';
	import { onDestroy } from 'svelte';

	import type { EditorState } from '../editor/editor-state.svelte';
	import type { ExportUiState } from '../export/export-ui.svelte';
	import type { AutosaveRecoveryController } from '../state/autosave-recovery.svelte';
	import { useViewerCustomization } from '../state/viewer-customization.svelte';
	import type { ViewerOptionsState } from '../state/viewer-options.svelte';
	import type { ViewerParityUiState } from '../state/viewer-parity-ui.svelte';
	import AutosaveRecoveryDialog from './AutosaveRecoveryDialog.svelte';
	import ComparePanel from './ComparePanel.svelte';
	import CustomShowsDialog from './CustomShowsDialog.svelte';
	import HeaderFooterPanel from './HeaderFooterPanel.svelte';
	import ChartFormatPanel from './inspector/ChartFormatPanel.svelte';
	import KeepAnnotationsDialog from './KeepAnnotationsDialog.svelte';
	import NotesPageView from './NotesPageView.svelte';
	import OutlineViewOverlay from './OutlineViewOverlay.svelte';
	import PrintDialog from './PrintDialog.svelte';
	import ReadingViewOverlay from './ReadingViewOverlay.svelte';
	import RehearseTimings from './RehearseTimings.svelte';
	import EquationEditorDialog from './ribbon/insert/EquationEditorDialog.svelte';
	import SettingsDialog from './SettingsDialog.svelte';
	import SetUpSlideShowDialog from './SetUpSlideShowDialog.svelte';
	import ShortcutPanel from './ShortcutPanel.svelte';
	import SlideSorterOverlay from './SlideSorterOverlay.svelte';

	const {
		ui,
		notesPage,
		editor,
		exportUi,
		slides,
		canvasSize,
		mediaDataUrls,
		current,
		fullscreen,
		locale,
		themeKey,
		themeCatalog,
		onsetthemekey,
		availableLocales,
		onsetlocale,
		onnotes,
		onselectslide,
		onmoveslide,
		onrunshow,
		optionsState,
		autosaveRecovery,
		aiEnabled = false,
		collabActive = false,
		hostHiddenActions,
	}: {
		/** What the host hides, for the tabs Customize Ribbon lists. */
		hostHiddenActions?: readonly ToolbarActionId[];
		ui: ViewerParityUiState;
		/** What View > Notes Page needs from the loaded deck beyond its slides. */
		notesPage: Pick<
			NotesPageViewState,
			'deckLoad' | 'notesSize' | 'theme' | 'tableStyleMap' | 'fieldSources'
		>;
		editor: EditorState;
		optionsState: ViewerOptionsState;
		/** Crash-recovery probe; renders its prompt when there is one to offer. */
		autosaveRecovery: AutosaveRecoveryController;
		exportUi: ExportUiState;
		slides: PptxSlide[];
		canvasSize: CanvasSize;
		mediaDataUrls: Map<string, string>;
		current: number;
		fullscreen: boolean;
		/** Effective locale (host `locale` prop, or the user's Options > Language choice). */
		locale: string;
		/** Effective File > Options > Appearance selection, threaded to `SettingsDialog`. */
		themeKey: string;
		themeCatalog: readonly ThemeCatalogEntry[];
		onsetthemekey: (key: string) => void;
		availableLocales?: readonly LocaleCatalogEntry[];
		onsetlocale: (code: string) => void;
		/** Commit notes to a slide and tell the host. */
		onnotes: (notes: string, segments: TextSegment[], slideIndex: number) => void;
		onselectslide: (index: number) => void;
		onmoveslide: (from: number, to: number) => void;
		/** Start the slide show from its first slide (Custom Shows dialog > Show). */
		onrunshow?: () => void;
		/** When true, the Options dialog shows an AI section (chat-log export). */
		aiEnabled?: boolean;
		/** Live collaboration session state, for the Options > Add-ins status column. */
		collabActive?: boolean;
	} = $props();

	/**
	 * Land on the slide a sorter keyboard command produced.
	 *
	 * The slide controllers return the new active index and change nothing else:
	 * the viewer's own slide count and current index are synced by the navigate
	 * callback, exactly as the ribbon's Duplicate / Delete entries do it. Calling
	 * the controller alone grew the deck to eight slides while the status bar and
	 * the thumbnail rail stayed on seven, which reads as the shortcut doing
	 * nothing at all.
	 */
	function navigateAfterSlideOp(index: number | null): void {
		if (index !== null) {
			onselectslide(index);
		}
	}
	// Host-removed dialogs never open, whatever path set their flag.
	const customization = useViewerCustomization();
	const slidePackageClipboard = createSlidePackageClipboard({
		getCollaborationDoc: () => editor.getExternalCollaborationDoc?.(),
		getSnapshot: () => {
			const handler = editor.getHandler();
			return handler
				? {
						handler,
						slides: editor.slides,
						templateElementsBySlideId: editor.templateElementsBySlideId,
						editable: editor.editable,
						allowExternalImages: ui.allowExternalImages(),
						tableStyles: editor.getTableStyleOptions(),
					}
				: null;
		},
		notify: (toast) => editor.notify(toast),
		commit: (result) => {
			editor.commitSlides(result.slides, 'Paste slides');
			editor.adoptHandler(result.handler, true, result.data);
			editor.templateElementsBySlideId = result.templateElementsBySlideId;
			editor.slideMasters = result.data.slideMasters ?? [];
			editor.adoptImportedParts(result);
			for (const [path, url] of result.mediaUrls) mediaDataUrls.set(path, url);
			onselectslide(result.insertAt);
		},
	});
	editor.importSlides = (source, indexes, options) =>
		slidePackageClipboard.importSlides(editor.currentSlideIndex + 1, source, indexes, options);
	onDestroy(() => {
		editor.importSlides = undefined;
		slidePackageClipboard.dispose();
	});
</script>

{#if ui.setupSlideShowOpen}
	<SetUpSlideShowDialog
		properties={editor.presentationProperties}
		customShows={editor.customShows}
		slideCount={slides.length}
		onclose={() => (ui.setupSlideShowOpen = false)}
		onsave={(next) => {
			editor.presentationMetadata.updatePresentationProperties(next);
			ui.activeCustomShowId = resolveAuthoredCustomShowId(next, editor.customShows) ?? null;
		}}
	/>
{/if}
{#if ui.headerFooterOpen}
	<HeaderFooterPanel
		value={editor.headerFooter}
		onclose={() => (ui.headerFooterOpen = false)}
		onapply={(next) => editor.presentationMetadata.updateHeaderFooter(next)}
	/>
{/if}
{#if ui.settingsOpen && customization.isDialogAvailable('options')}
	<SettingsDialog
		{optionsState}
		hiddenActions={hostHiddenActions}
		onclose={() => (ui.settingsOpen = false)}
		{themeKey}
		{themeCatalog}
		{onsetthemekey}
		{locale}
		{availableLocales}
		{onsetlocale}
		{aiEnabled}
		{collabActive}
		customFontFamilies={editor.customFontFamilies}
		oncustomfont={(family) =>
			(editor.customFontFamilies = editor.customFontFamilies.includes(family)
				? editor.customFontFamilies
				: [...editor.customFontFamilies, family])
		}
	/>
{/if}
{#if ui.shortcutsOpen}<ShortcutPanel onclose={() => (ui.shortcutsOpen = false)} />{/if}
{#if ui.compare.open && customization.isPanelVisible('comparePane')}
	<ComparePanel compare={ui.compare} onclose={() => (ui.compare.open = false)} />
{/if}
{#if ui.printSettingsOpen && customization.isDialogAvailable('print')}
	<PrintDialog
		slideCount={slides.length}
		{current}
		onclose={() => (ui.printSettingsOpen = false)}
		onprint={(options) => exportUi.runPrint(options)}
		defaultSettings={optionsState.printDefaults}
	/>
{/if}
<RehearseTimings
	rehearse={ui.rehearse}
	onsave={() => ui.rehearse.save(editor)}
	ondiscard={() => ui.rehearse.discard()}
/>
{#if ui.customShowsOpen}
	<CustomShowsDialog
		shows={editor.customShows}
		slides={editor.slides}
		activeShowId={ui.activeCustomShowId}
		onclose={() => (ui.customShowsOpen = false)}
		onsave={(shows, cleared) => {
			editor.presentationMetadata.updateCustomShows(shows);
			if (cleared) editor.commitSlides(cleared);
		}}
		onsetactive={(id) => (ui.activeCustomShowId = id)}
		onrun={() => onrunshow?.()}
	/>
{/if}
{#if !fullscreen}<ChartFormatPanel {editor} />{/if}
{#if ui.slideSorterOpen}
	<SlideSorterOverlay
		{slides}
		clipboardSourceSlides={editor.slides}
		clipboardTemplates={editor.templateElementsBySlideId}
		getDeck={() => editor.getHandler()}
		{canvasSize}
		{mediaDataUrls}
		{current}
		canEdit={editor.editable}
		onselect={onselectslide}
		onmove={onmoveslide}
		ondelete={(index) => navigateAfterSlideOp(editor.slidesOps.deleteSlideAtIndex(index))}
		onduplicate={(index) => navigateAfterSlideOp(editor.slidesOps.duplicateSlideAtIndex(index))}
		canCopy={isCopyAllowed(customization.resolved)}
		oncopysystem={(indexes) => slidePackageClipboard.copy(indexes)}
		onpastesystem={(insertAt) => slidePackageClipboard.paste(insertAt)}
		onpaste={(request) => navigateAfterSlideOp(editor.slidesOps.pasteSlides(request))}
		ontogglehidden={(index) => editor.slidesOps.toggleSlideHidden(index)}
		onclose={() => (ui.slideSorterOpen = false)}
	/>
{/if}
{#if ui.outlineViewOpen}
	<OutlineViewOverlay
		slides={editor.slides}
		{canvasSize}
		canEdit={editor.editable}
		oncommit={(next) => editor.commitSlides(next)}
		onactiveslide={onselectslide}
		onclose={() => (ui.outlineViewOpen = false)}
	/>
{/if}
{#if ui.notesPageOpen}
	<NotesPageView
		deck={{
			...notesPage,
			slides: editor.slides,
			slideIndex: current,
			canvasSize,
			notesMaster: editor.notesMaster,
			templateElementsBySlideId: editor.templateElementsBySlideId,
			mediaDataUrls,
			linkedContent: ui.allowExternalImages(),
			canEdit: editor.editable,
		}}
		{onnotes}
		onobjects={(index, notesShapes) =>
			editor.commitSlides(updateSlide(editor.slides, index, { notesShapes }))
		}
		{onselectslide}
		onclose={() => (ui.notesPageOpen = false)}
	/>
{/if}
<!-- For an equation of the notes: the one on Insert is there only while that tab shows. -->
<EquationEditorDialog
	{editor}
	{canvasSize}
	open={Boolean(editor.equationOps.notes) && customization.isDialogAvailable('equation')}
	onclose={() => editor.equationOps.close()}
/>
{#if ui.readingViewOpen}
	<ReadingViewOverlay
		{slides}
		{canvasSize}
		{mediaDataUrls}
		activeSlideIndex={current}
		onexit={(index) => {
			ui.readingViewOpen = false;
			onselectslide(index);
		}}
	/>
{/if}
<!-- A running show has no editor chrome, and this prompt is modal: left mounted
     it puts a full-area backdrop over the stage that swallows action-button
     clicks. The offer is deferred, not dropped. -->
{#if shouldShowAutosaveRecoveryPrompt({ prompt: autosaveRecovery.prompt, presenting: fullscreen })}
	<AutosaveRecoveryDialog
		prompt={autosaveRecovery.prompt!}
		discarding={autosaveRecovery.discarding}
		onrestore={() => void autosaveRecovery.restore()}
		ondiscard={() => void autosaveRecovery.discard()}
	/>
{/if}
{#if ui.keepAnnotationsOpen}
	<KeepAnnotationsDialog
		annotationCount={ui.annotations.count}
		slideCount={ui.annotations.slideCount}
		onkeep={() => {
			ui.annotations.keep(editor);
			ui.keepAnnotationsOpen = false;
		}}
		ondiscard={() => {
			ui.annotations.clear();
			ui.keepAnnotationsOpen = false;
		}}
	/>
{/if}
