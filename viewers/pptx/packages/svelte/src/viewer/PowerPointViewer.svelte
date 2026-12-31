<script lang="ts">
	import { bindTableViewOptions, mountPowerPointVba, slideShowChrome } from 'ooxml-ui/pptx';
	import {
		attachViewerHyperlinks,
		attachDrawCanvas,
		createDrawCanvasPort,
		notifyDrawCanvas,
		installTouchPress,
		createCloudDocumentController,
		createSaveProgressController,
		INSPECTOR_PANEL_DEFAULT_WIDTH,
		resolveCollaborationConfig,
		resolveViewerRootOptions,
		themeToCssVars,
	} from 'ooxml-ui/pptx';
	import type { PowerPointViewerAPI, ViewerCustomizationApi, ViewerMode } from 'ooxml-ui/pptx';
	import {
		installSvgIdScope,
		isRibbonCommandChange,
		isRibbonCommandClick,
		signatureLoadNotice,
		signatureStatusView,
	} from 'ooxml-ui/pptx';
	import { createRibbonDisplayController, RIBBON_AUTO_COLLAPSE_MEDIA } from 'ooxml-ui/pptx';
	/**
	 * PowerPointViewer: the Svelte 5 viewer root. It is deliberately thin
	 * composition: every reactive controller (loader, editor, collaboration,
	 * presentation, export, AI, options) is built by `createViewerState`, all
	 * heavy logic lives in `pptx-viewer-core` / `pptx-viewer-shared` and this
	 * package's `.ts` modules, and the chrome / overlay markup lives in
	 * `components/`. What is left here is the prop contract, the DOM-bound
	 * locals the composition needs getters for (`bind:this` targets and the
	 * measured viewport), and the imperative instance API, which Svelte
	 * requires the component itself to `export`.
	 */
	import { onDestroy } from 'svelte';

	import { createTranslator } from '../i18n/translator';
	import { aiAssistants } from './ai-assistant-registry';
	import CollaborationChrome from './collab/components/CollaborationChrome.svelte';
	import AiDock from './components/ai/AiDock.svelte';
	import CompatibilityToasts from './components/CompatibilityToasts.svelte';
	import EditorChromeStyle from './components/EditorChromeStyle.svelte';
	import ExportProgressModal from './components/ExportProgressModal.svelte';
	import ExternalContentBar from './components/ExternalContentBar.svelte';
	import MobileActionSheets from './components/MobileActionSheets.svelte';
	import PresentationOverlays from './components/PresentationOverlays.svelte';
	import AccessibilityPane from './components/ribbon/review/AccessibilityPane.svelte';
	import RibbonCustomizationStyle from './components/RibbonCustomizationStyle.svelte';
	import SignatureStrippedDialog from './components/SignatureStrippedDialog.svelte';
	import VersionHistoryPanel from './components/VersionHistoryPanel.svelte';
	import ViewerChrome from './components/ViewerChrome.svelte';
	import ViewerGlobalStyles from './components/ViewerGlobalStyles.svelte';
	import ViewerMain from './components/ViewerMain.svelte';
	import ViewerParityOverlays from './components/ViewerParityOverlays.svelte';
	import ViewerStatusBar from './components/ViewerStatusBar.svelte';
	import ViewerThemeEditor from './components/ViewerThemeEditor.svelte';
	import { presentationSwipe } from './presentation-swipe';
	import { provideCoach } from './state/coach';
	import { provideCommentRead } from './state/comment-read-state.svelte';
	import { controllerState } from './state/controller-state';
	import { createViewerState } from './state/create-viewer-state.svelte';
	import { provideDesigner } from './state/designer.svelte';
	import { provideElementRenderErrorReporter } from './state/element-render-errors';
	import { useHostFonts } from './state/host-fonts.svelte';
	import { provideNarration } from './state/narration';
	import { provideNotesBarHeight } from './state/notes-bar-height.svelte';
	import { provideRibbonAddIns } from './state/ribbon-add-ins';
	import { ThemeLocaleState } from './state/theme-locale.svelte';
	import {
		effectiveHiddenActions,
		followDeckLoading,
		nextRibbonScopeToken,
		useCustomizationConstraints,
		useViewerCustomizationRoot,
	} from './state/viewer-customization.svelte';
	import { provideRegionBase } from './state/viewer-regions';
	import { resolveViewerDocument, toViewerStateOptions } from './state/viewer-state-options';
	import { useWindowViewport } from './state/window-viewport.svelte';
	import { styleToString } from './style';
	import type { PowerPointViewerProps } from './types';

	const props: PowerPointViewerProps = $props();
	// Only the defaulted props get an alias; the rest are read as `props.x`, which
	// is what keeps them reactive (a destructured top-level read would snapshot).
	const className = $derived(props.class ?? '');
	// `showToolbar` / `showThumbnails` / `showCompatibilityToasts` defaults are
	// shared with every binding.
	const rootOptions = $derived(resolveViewerRootOptions(props));
	const showThumbnails = $derived(rootOptions.showThumbnails);
	const showToolbar = $derived(rootOptions.showToolbar);
	const showCompatibilityToasts = $derived(rootOptions.showCompatibilityToasts);
	const showNotes = $derived(props.showNotes ?? true);

	// Host `fonts`: registered before the first load starts, which waits for them (bounded).
	const hostFonts = useHostFonts(() => props.fonts);

	// Theme + locale selection (File > Options Appearance/Language, Design tab).
	const themeLocale = new ThemeLocaleState({
		getDefaultThemeKey: () => props.defaultThemeKey,
		getAvailableThemes: () => props.availableThemes,
		getThemeProp: () => props.theme,
		getOnThemeChange: () => props.onThemeChange,
		getDefaultLocale: () => props.defaultLocale,
		getLocaleProp: () => props.locale ?? 'en',
		getOnLocaleChange: () => props.onLocaleChange,
	});
	const t = createTranslator(() => themeLocale.effectiveLocale);

	// DOM-bound locals: `bind:this` / child-reported values the composition can
	// only read through getters, since the markup that owns them lives here.
	// eslint-disable-next-line prefer-const
	let rootEl = $state<HTMLDivElement>();
	// eslint-disable-next-line prefer-const
	let stageHolderEl = $state<HTMLDivElement>();
	// eslint-disable-next-line prefer-const
	let masterScale = $state(1);
	// eslint-disable-next-line prefer-const
	let viewportWidth = $state(0);
	// eslint-disable-next-line prefer-const
	let viewportHeight = $state(0);

	// Host UI customisation (`customization` prop + the imperative API below).
	const customization = useViewerCustomizationRoot(
		() => props.customization,
		() => props.allowExternalContent,
		() => props.googleFonts,
	);
	provideRibbonAddIns(() => props.ribbonAddIns);
	// The host's element render error reporter, read by every `ElementBoundary` on every surface.
	provideElementRenderErrorReporter(() => props.onElementRenderError);
	const ribbonScope = nextRibbonScopeToken();
	// A file opened from a File > Open cloud place brings its own storage, name and edit right
	// until another document is loaded (shared `render/cloud-open`).
	const cloudDocument = createCloudDocumentController();
	const saveProgress = createSaveProgressController();
	const cloudFile = controllerState(cloudDocument);
	const documentView = $derived(
		resolveViewerDocument(props, cloudFile.current.file, cloudFile.current.created),
	);
	const vm = createViewerState(
		toViewerStateOptions(
			() => props,
			{
				t,
				getStageHolderEl: () => stageHolderEl,
				getRootEl: () => rootEl,
				getViewportWidth: () => viewportWidth,
				getViewportHeight: () => viewportHeight,
				getMasterScale: () => masterScale,
				getCustomization: () => customization.resolved,
				hostFonts,
			},
			cloudDocument,
			saveProgress,
		),
	);
	onDestroy(() => vm.destroy());
	provideCommentRead({
		vm,
		customization: () => customization.resolved,
		root: () => rootEl,
		translate: t,
	});
	// What the show draws and accepts in this tab (shared with every binding): an
	// audience display mirrors the presenter and acts on none of its own slide
	// input, and its root carries the audience class and attribute (#1138).
	const showChrome = slideShowChrome(vm.presenterSession.isAudience);
	const drawCanvasPort = createDrawCanvasPort(
		() => ({
			slides: vm.editor.slides,
			index: vm.editor.currentSlideIndex,
			mode: vm.viewerMode,
			canEdit: vm.editingActive,
			editingTemplate: vm.editor.editTemplateMode,
		}),
		() => (next, selectedId) => {
			vm.editor.commitSlides(next);
			vm.editor.select(selectedId);
		},
	);
	$effect(() => rootEl && attachDrawCanvas(rootEl, drawCanvasPort));
	$effect(() => (rootEl ? bindTableViewOptions(vm.editor.tableView, rootEl) : undefined));
	$effect(() => {
		drawCanvasPort.getSlide();
		if (rootEl) notifyDrawCanvas(rootEl);
	});
	// One id scheme for every painted copy of a slide: see `installSvgIdScope`.
	$effect(() => installSvgIdScope());
	$effect(() => {
		const editable = vm.editingActive;
		if (!rootEl) {
			return;
		}
		return attachViewerHyperlinks(rootEl, {
			translate: t,
			getState: () => ({
				slide: vm.activeSlide,
				slideCount: vm.editor.slides.length,
				currentSlideIndex: vm.viewer.current,
				editable,
				presenting: vm.viewerMode === 'present',
			}),
			goToSlide: (index) => vm.viewer.goTo(index),
			onHyperlinkClick: (link) => props.onhyperlinkclick?.(link),
			confirmExternalHyperlink: (url) => vm.optionsState.confirmHyperlink(url, t, rootEl),
		});
	});
	// Touch long-press / double-tap (issue #290): iOS Safari fires no contextmenu
	// on a long-press and no reliable dblclick, so the shared installer synthesises
	// them on the controls that opt in with `data-pptx-touch-press`.
	$effect(() => (rootEl ? installTouchPress(rootEl) : undefined));
	followDeckLoading(customization, () => vm.loader.deckLoading);
	useCustomizationConstraints(customization, vm.optionsState);

	// Ribbon Display Options: one controller per viewer, created here and never per render.
	// The host's `ribbonDisplay` prop and File > Options > "Collapse the ribbon automatically"
	// are pushed into it; the user's own picks come back through `onribbondisplaychange`.
	const ribbonDisplayController = createRibbonDisplayController({
		initial: props.ribbonDisplay,
		onChange: (mode) => props.onribbondisplaychange?.(mode),
		quickAccessVisible: vm.optionsState.options.quickAccess.visible,
		quickAccessAvailable: customization.isPanelVisible('quickAccessToolbar'),
		onQuickAccessVisibleChange: (visible) =>
			vm.optionsState.setValue('quickAccess', 'visible', visible),
	});
	$effect(() => {
		ribbonDisplayController.setMode(props.ribbonDisplay);
	});
	$effect(() => {
		ribbonDisplayController.setAutoCollapse(
			Boolean(vm.optionsState.options.general.collapseRibbonAutomatically),
		);
	});
	$effect(() => {
		ribbonDisplayController.setQuickAccessVisible(vm.optionsState.options.quickAccess.visible);
	});
	$effect(() => {
		ribbonDisplayController.setQuickAccessAvailable(
			customization.isPanelVisible('quickAccessToolbar'),
		);
	});
	$effect(() => {
		if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') {
			return;
		}
		const short = window.matchMedia(RIBBON_AUTO_COLLAPSE_MEDIA);
		const onShort = (): void => ribbonDisplayController.setShortViewport(short.matches);
		onShort();
		short.addEventListener('change', onShort);
		return () => short.removeEventListener('change', onShort);
	});
	$effect(() => {
		if (typeof document === 'undefined') {
			return;
		}
		const pendingCommandClicks = new WeakSet<Event>();
		const inRibbon = (event: Event): boolean =>
			event
				.composedPath()
				.some((node) => node instanceof Element && node.matches('[data-pptx-chrome="ribbon"]'));
		// A press outside the ribbon and its reveal strip puts the peeked commands away; a press
		// inside it, but outside the menu and its button, closes the menu.
		const onPointerDown = (event: PointerEvent): void => {
			const path = event.composedPath();
			const inside = (selector: string): boolean =>
				path.some((node) => node instanceof Element && node.matches(selector));
			if (!inside('[data-pptx-chrome="ribbon"]') && !inside('[data-pptx-chrome="ribbon-reveal"]')) {
				ribbonDisplayController.dismiss();
			} else if (
				!inside('[data-pptx-chrome="ribbon-display-menu"]') &&
				!inside('[data-pptx-chrome="ribbon-display-options"]')
			) {
				ribbonDisplayController.setMenuOpen(false);
			}
		};
		const onClickCapture = (event: MouseEvent): void => {
			if (
				ribbonDisplayController.getSnapshot().peek &&
				inRibbon(event) &&
				isRibbonCommandClick(event)
			) {
				pendingCommandClicks.add(event);
			}
		};
		const onClickBubble = (event: MouseEvent): void => {
			if (pendingCommandClicks.has(event)) {
				pendingCommandClicks.delete(event);
				ribbonDisplayController.commandExecuted();
			}
		};
		const onChange = (event: Event): void => {
			if (
				ribbonDisplayController.getSnapshot().peek &&
				inRibbon(event) &&
				isRibbonCommandChange(event)
			) {
				ribbonDisplayController.commandExecuted();
			}
		};
		// Only this viewer's shortcuts: the focus is inside its root, or nowhere in particular.
		const onKeydown = (event: KeyboardEvent): void => {
			const target = event.target as Node | null;
			if (rootEl && (target === document.body || (target !== null && rootEl.contains(target)))) {
				ribbonDisplayController.handleKeydown(event);
			}
		};
		document.addEventListener('pointerdown', onPointerDown);
		document.addEventListener('click', onClickCapture, true);
		document.addEventListener('click', onClickBubble);
		document.addEventListener('change', onChange);
		document.addEventListener('keydown', onKeydown);
		return () => {
			document.removeEventListener('pointerdown', onPointerDown);
			document.removeEventListener('click', onClickCapture, true);
			document.removeEventListener('click', onClickBubble);
			document.removeEventListener('change', onChange);
			document.removeEventListener('keydown', onKeydown);
		};
	});
	const aiEnabled = $derived(Boolean(props.ai) && customization.isFeatureEnabled('ai'));
	// A handle from `pptx-svelte-viewer/ai` brings its config and panel loader; any other
	// value is a plain config for the viewer's own lazy panel, as before.
	const aiAssistant = $derived(aiEnabled ? aiAssistants.resolve(props.ai) : undefined);
	const hostHiddenActions = $derived(
		effectiveHiddenActions(customization.resolved, props.hiddenActions),
	);
	const hiddenActions = $derived([
		...hostHiddenActions,
		...vm.optionsState.hiddenRibbonTabs(hostHiddenActions),
	]);

	// Stable controller references (the bag is built once and never reassigned).
	// svelte-ignore state_referenced_locally
	const { loader, viewer, editor, parityUi, compatToasts, collab, dialogs, exportUi } = vm;
	provideDesigner({
		editor,
		viewer,
		root: () => rootEl ?? null,
		canvasSize: () => loader.canvasSize,
		isPresenting: () => viewer.isFullscreen || vm.presenterMode,
		peerSlides: () => collab.remotePresences.map((peer) => peer.activeSlideIndex),
		options: () => customization.resolved.designer,
		panes: [
			{
				isOpen: () => vm.chromeUi.inspectorOpen,
				setOpen: (isOpen) => (vm.chromeUi.inspectorOpen = isOpen),
			},
			{
				isOpen: () => parityUi.selectionPaneOpen,
				setOpen: (isOpen) => (parityUi.selectionPaneOpen = isOpen),
			},
		],
		locale: () => themeLocale.effectiveLocale,
		translate: (key) => t(key),
	});
	provideCoach({
		live: vm.liveController,
		root: () => rootEl ?? null,
		slides: () => editor.slides,
		startShow() {
			vm.presentation.firstSlide();
			vm.setActiveMobileSheet(null);
			vm.onFullscreenToggle();
		},
		options: () => customization.resolved.coach,
		locale: () => themeLocale.effectiveLocale,
		translate: (key) => t(key),
	});
	provideNarration({
		live: vm.liveController,
		root: () => rootEl ?? null,
		slides: () => editor.slides,
		canvasSize: () => loader.canvasSize,
		canEdit: () => editor.editable && customization.isFeatureEnabled('recordNarration'),
		startShow(from) {
			if (from === 'beginning') {
				vm.presentation.firstSlide();
			}
			// The menu of a phone would count as a question that is still open after the show.
			vm.setActiveMobileSheet(null);
			vm.onFullscreenToggle();
		},
		commitSlides: (slides) => editor.commitSlides(slides, t('pptx.ribbon.tab.record')),
		locale: () => themeLocale.effectiveLocale,
		translate: (key) => t(key),
	});
	let vbaSession = $state.raw<ReturnType<typeof mountPowerPointVba>>();
	$effect(() => {
		if (!rootEl) return;
		const mounted = mountPowerPointVba(rootEl, {
			name: () => documentView.fileName ?? documentView.filePath,
			locale: () => themeLocale.effectiveLocale,
			readOnly: () => !vm.editingActive,
			slides: () => editor.slides,
			editingText: () => vm.controller.editingId !== null,
			updateElements: (updates) => vm.deck.updateElements(updates),
			activeContent: () => customization.resolved.activeContent,
			onChange: () => {
				editor.dirty = true;
				vm.autosaveCtl.markVbaEdited();
			},
		});
		vbaSession = mounted;
		return () => mounted.dispose();
	});
	$effect(() => vbaSession?.document(loader.loading || loader.error ? null : loader.handler));
	// The one signature presentation every chrome surface reads, in the current UI locale.
	const signatureView = $derived(
		signatureStatusView(loader.signatures, themeLocale.effectiveLocale),
	);
	compatToasts.setSignatureNotice(() => signatureLoadNotice(signatureView));

	// Emit CSS custom properties ONLY for an explicitly chosen theme, matching
	// React's `useThemeStyle` (returns nothing when no theme is set). Emitting a
	// full `defaultCssVars()` palette here would hard-override any `--pptx-*`
	// vars a host sets on `:root`, freezing the chrome to the built-in dark
	// palette; instead the chrome's own `var(--pptx-*, <dark fallback>)` lookups
	// resolve against the host `:root` (or the dark fallbacks when standalone).
	const rootStyle = $derived(styleToString(themeToCssVars(themeLocale.effectiveTheme)));

	// The compat-toast stack's right inset when a right-docked panel (format/
	// inspector or AI chat) is open: the viewer root it is anchored to spans
	// the FULL chrome width including that panel, so without this the
	// stack's `right: 12px` lands under the panel's own content (it visually
	// overlapped the Properties panel's "Presentation" section) instead of
	// clear of it. Below the 768px breakpoint (mirrors React's/Vue's
	// `useIsMobile(768)`) the panel docks full-width/bottom instead of to the
	// right, so no inset applies there.
	const compatToastViewport = useWindowViewport();
	// Live height of the docked notes strip (reported by `NotesPanel`), so the
	// stack clears it instead of overlapping it; 0 while the strip is absent.
	const notesBar = provideNotesBarHeight();
	const compatToastRightInset = $derived(
		compatToastViewport.width >= 768 && (vm.chromeUi.inspectorOpen || vm.ai.panelOpen)
			? INSPECTOR_PANEL_DEFAULT_WIDTH
			: 0,
	);

	// ── Imperative API (exposed on the component instance) ────────────────
	// Svelte requires these `export`s to live on the component, but every body
	// is built in `editor/`, `export/` and `state/` modules.
	export const undo = vm.editingApi.undo;
	export const redo = vm.editingApi.redo;
	export const canUndo = vm.editingApi.canUndo;
	export const canRedo = vm.editingApi.canRedo;
	export const deleteSelected = vm.editingApi.deleteSelected;
	export const getSelectedElementId = vm.editingApi.getSelectedElementId;
	export const save = vm.editingApi.save;
	export const downloadAs = vm.editingApi.downloadAs;
	export const downloadPptx = vm.editingApi.downloadPptx;
	export const getContent = vm.editingApi.save;
	export const getSaveRevision = vm.editingApi.getSaveRevision;
	export const getSaveSnapshot = vm.editingApi.getSaveSnapshot;
	export const acknowledgeSave = vm.editingApi.acknowledgeSave;
	export const setLiveEnabled = vm.setLiveEnabled;
	export const exportSlidePng = vm.exportingApi.exportSlidePng;
	export const copySlideAsImage = vm.exportingApi.copySlideAsImage;
	export const exportPdf = vm.exportingApi.exportPdf;
	export const exportGif = vm.exportingApi.exportGif;
	export const exportVideo = vm.exportingApi.exportVideo;
	export const print = vm.exportingApi.print;
	export const goTo = vm.deck.goTo;
	export const goPrev = vm.deck.goPrev;
	export const goNext = vm.deck.goNext;
	export const getZoom = vm.deck.getZoom;
	export const setZoom = vm.deck.setZoom;
	export const zoomIn = vm.deck.zoomIn;
	export const zoomOut = vm.deck.zoomOut;
	export const zoomReset = vm.deck.zoomReset;
	export const getMode = (): ViewerMode => vm.deck.getMode();
	export const setMode = vm.deck.setMode;
	export const getActiveSlideIndex = vm.deck.getActiveSlideIndex;
	export const setActiveSlideIndex = vm.deck.setActiveSlideIndex;
	export const getSlideCount = vm.deck.getSlideCount;
	export const isDirty = vm.deck.isDirty;
	export const getActiveTool = vm.deck.getActiveTool;
	export const setActiveTool = vm.deck.setActiveTool;
	export const setDrawingColor = vm.deck.setDrawingColor;
	export const setDrawingWidth = vm.deck.setDrawingWidth;
	export const getAiBridge = vm.deck.getAiBridge;
	export const getSlides = vm.deck.getSlides;
	export const getSlide = vm.deck.getSlide;
	export const getActiveSlide = vm.deck.getActiveSlide;
	export const getElements = vm.deck.getElements;
	export const getElementById = vm.deck.getElementById;
	export const addElement = vm.deck.addElement;
	export const updateElement = vm.deck.updateElement;
	export const updateElements = vm.deck.updateElements;
	export const deleteElements = vm.deck.deleteElements;
	export const duplicateElement = vm.deck.duplicateElement;
	export const getSelectedElementIds = vm.deck.getSelectedElementIds;
	export const selectElements = vm.deck.selectElements;
	export const clearSelection = vm.deck.clearSelection;
	export const addSlide = vm.deck.addSlide;
	export const deleteSlides = vm.deck.deleteSlides;
	export const duplicateSlides = vm.deck.duplicateSlides;
	export const moveSlide = vm.deck.moveSlide;
	export const toggleHideSlides = vm.deck.toggleHideSlides;
	// oxfmt-ignore
	export const { getCustomization, setCustomization, updateCustomization, resetCustomization, hideRibbonTab, showRibbonTab, hideRibbonGroup, showRibbonGroup, hideRibbonControl, showRibbonControl, hideToolbarButton, showToolbarButton, hideOptionsPage, showOptionsPage, hideOptionsSection, showOptionsSection, hideSetting, showSetting, lockSetting, unlockSetting, setSettingDefault, hideBackstagePage, showBackstagePage, hideBackstageCard, showBackstageCard, hideContextMenuCommand, showContextMenuCommand, hideCanvasContextMenuCommand, showCanvasContextMenuCommand, disableShortcut, enableShortcut, remapShortcut, setPanelVisible, setFeatureEnabled, setDialogAvailable, setCapability, setRegion, addBackstagePage, removeBackstagePage } = customization.api;
	// ONE object holds the full public instance API (everything exported above plus the
	// customization helpers). Every member is a stable function reading live state, so the object
	// is live; it backs `context.viewer` for host regions.
	const publicApi = {
		undo,
		redo,
		canUndo,
		canRedo,
		deleteSelected,
		getSelectedElementId,
		save,
		downloadAs,
		downloadPptx,
		getContent,
		getSaveRevision,
		getSaveSnapshot,
		acknowledgeSave,
		setLiveEnabled,
		exportSlidePng,
		copySlideAsImage,
		exportPdf,
		exportGif,
		exportVideo,
		print,
		goTo,
		goPrev,
		goNext,
		getZoom,
		setZoom,
		zoomIn,
		zoomOut,
		zoomReset,
		getMode,
		setMode,
		getActiveSlideIndex,
		setActiveSlideIndex,
		getSlideCount,
		isDirty,
		getActiveTool,
		setActiveTool,
		setDrawingColor,
		setDrawingWidth,
		getAiBridge,
		getSlides,
		getSlide,
		getActiveSlide,
		getElements,
		getElementById,
		addElement,
		updateElement,
		updateElements,
		deleteElements,
		duplicateElement,
		getSelectedElementIds,
		selectElements,
		clearSelection,
		addSlide,
		deleteSlides,
		duplicateSlides,
		moveSlide,
		toggleHideSlides,
		getCustomization,
		setCustomization,
		updateCustomization,
		resetCustomization,
		hideRibbonTab,
		showRibbonTab,
		hideRibbonGroup,
		showRibbonGroup,
		hideRibbonControl,
		showRibbonControl,
		hideToolbarButton,
		showToolbarButton,
		hideOptionsPage,
		showOptionsPage,
		hideOptionsSection,
		showOptionsSection,
		hideSetting,
		showSetting,
		lockSetting,
		unlockSetting,
		setSettingDefault,
		hideBackstagePage,
		showBackstagePage,
		hideBackstageCard,
		showBackstageCard,
		hideContextMenuCommand,
		showContextMenuCommand,
		hideCanvasContextMenuCommand,
		showCanvasContextMenuCommand,
		disableShortcut,
		enableShortcut,
		remapShortcut,
		setPanelVisible,
		setFeatureEnabled,
		setDialogAvailable,
		setCapability,
		setRegion,
		addBackstagePage,
		removeBackstagePage,
	} as unknown as PowerPointViewerAPI & ViewerCustomizationApi;
	customization.regionContextReady = true;
	provideRegionBase(() => ({
		viewer: publicApi,
		mode: vm.viewerMode,
		// The exact value the built-in edit gate uses (edit prop, capabilities.edit, Protected View,
		// collaboration read-only, fullscreen).
		canEdit: vm.editingActive,
		activeSlideIndex: viewer.current,
		slideCount: vm.deck.getSlideCount(),
		selectedElementIds: [...vm.editor.selection.ids],
		locale: themeLocale.effectiveLocale,
	}));
</script>

<svelte:document onfullscreenchange={vm.onFullscreenChange} />
<ViewerGlobalStyles />

<!-- svelte-ignore a11y_no_noninteractive_tabindex, a11y_no_noninteractive_element_interactions -->
<!-- The viewer root is a keyboard-navigable application region (slide navigation). -->
<div
	use:presentationSwipe={{
		isEnabled: () => viewer.isFullscreen && showChrome.stageInput,
		onNext: () => vm.presentation.advance(true),
		onPrevious: () => {
			if (!vm.presentation.retreat()) {
				viewer.prev();
			}
		},
	}}
	bind:this={rootEl}
	{...showChrome.rootAttributes}
	class={`pptx-svelte-viewer ${className} ${showChrome.rootClass ?? ''} ${vm.optionsState.rootClasses.join(' ')}`}
	class:pptx-svelte-fullscreen={viewer.isFullscreen}
	class:pptx-svelte-show-grid={parityUi.preferences.showGrid}
	class:pptx-svelte-show-rulers={parityUi.preferences.showRulers}
	class:pptx-svelte-show-guides={parityUi.showGuides}
	class:pptx-svelte-reduced-motion={parityUi.preferences.reducedMotion}
	style={rootStyle}
	data-pptx-theme-root
	data-office-language={themeLocale.effectiveLocale}
	data-pptx-editor-chrome
	data-pptx-ribbon-scope={ribbonScope}
	role="region"
	aria-label={t('pptx.titleBar.defaultFileName')}
	aria-busy={loader.loading}
	tabindex="0"
	onkeydown={vm.onKeydown}
	onwheel={vm.onWheel}
	onpointerdown={() => {
		if (vm.presenterSession.isAudience && !document.fullscreenElement) {
			void rootEl?.requestFullscreen?.().catch(() => undefined);
		}
	}}
>
	<EditorChromeStyle />
	<ViewerThemeEditor
		{editor}
		onthemechange={(next) => {
			loader.presentationTheme = next;
			loader.colorScheme = next.colorScheme;
		}}
	/>
	<RibbonCustomizationStyle scope={ribbonScope} />
	{#if showToolbar && vm.chromeVisible}
		<ViewerChrome
			{vm}
			ribbonDisplay={ribbonDisplayController}
			fileName={documentView.fileName}
			{showNotes}
			{hiddenActions}
			accountAuth={props.accountAuth}
			{aiEnabled}
			onpresenter={vm.enterPresenterView}
			{signatureView}
		/>
	{/if}
	<!-- PowerPoint's security bar sits under the ribbon, and shows even without the toolbar so
	     blocked linked content can still be enabled. -->
	{#if vm.chromeVisible && vm.externalContent.barVisible}
		<ExternalContentBar onenable={vm.externalContent.enable} onclose={vm.externalContent.close} />
	{/if}
	<ExportProgressModal
		open={exportUi.open}
		title={exportUi.title}
		progress={exportUi.progress}
		statusMessage={exportUi.status}
		oncancel={() => exportUi.cancel()}
	/>
	<!-- Compatibility-warning toasts: load diagnostics, hidden during a running
	     show like the rest of the editor chrome, and when the host sets
	     showCompatibilityToasts to false (warnings are still collected). -->
	{#if !viewer.isFullscreen && showCompatibilityToasts}
		<CompatibilityToasts
			toasts={compatToasts.visibleToasts}
			overflowCount={compatToasts.overflowCount}
			rightInset={compatToastRightInset}
			bottomInset={notesBar.height}
			ondismiss={(id) => compatToasts.dismiss(id)}
			ondismissall={() => compatToasts.dismissAll()}
		/>
	{/if}
	{#if vm.versionHistoryOpen}
		<VersionHistoryPanel
			filePath={documentView.filePath}
			storage={documentView.storage}
			onclose={() => (vm.versionHistoryOpen = false)}
			onrestore={vm.restoreVersion}
		/>
	{/if}
	{#if vm.signatureWarningOpen}
		<SignatureStrippedDialog
			signatureCount={signatureView.count}
			onclose={vm.closeSignatureWarning}
		/>
	{/if}
	<ViewerParityOverlays
		{hostHiddenActions}
		notesPage={{
			deckLoad: editor.seedNonce + vm.collab.roomJoins,
			notesSize: loader.notesCanvasSize,
			theme: loader.presentationTheme,
			tableStyleMap: loader.tableStyleMap,
			fieldSources: {
				headerFooter: editor.headerFooter,
				customProperties: editor.customProperties,
				firstSlideNumber: loader.firstSlideNumber,
			},
		}}
		ui={parityUi}
		{editor}
		{exportUi}
		onnotes={vm.onNotesCommit}
		slides={vm.displaySlides}
		canvasSize={loader.canvasSize}
		mediaDataUrls={loader.mediaDataUrls}
		current={viewer.current}
		fullscreen={viewer.isFullscreen}
		locale={themeLocale.effectiveLocale}
		themeKey={themeLocale.themeKey}
		themeCatalog={themeLocale.catalog}
		onsetthemekey={(key) => themeLocale.setThemeKey(key)}
		availableLocales={props.availableLocales}
		onsetlocale={(code) => themeLocale.setLocale(code)}
		onselectslide={(index) => viewer.goTo(index)}
		onmoveslide={vm.deck.moveSlide}
		onrunshow={() => {
			vm.presentation.firstSlide();
			vm.onFullscreenToggle();
		}}
		optionsState={vm.optionsState}
		autosaveRecovery={vm.autosaveRecovery}
		{aiEnabled}
		collabActive={vm.collab.active}
	/>
	<ViewerMain
		{vm}
		{t}
		{showThumbnails}
		{showNotes}
		ai={aiAssistant?.config}
		onnotesupdate={props.onnotesupdate}
		onstageholder={(el) => {
			stageHolderEl = el ?? undefined;
		}}
		onstageresize={(width, height) => {
			viewportWidth = width;
			viewportHeight = height;
		}}
		onscalechange={(next) => {
			masterScale = next;
		}}
	/>
	<PresentationOverlays {vm} />
	{#if vm.editingActive && vm.displaySlides.length > 0}
		<MobileActionSheets
			active={vm.activeMobileSheet}
			onactivechange={vm.setActiveMobileSheet}
			{editor}
			handler={loader.handler}
			presentationTheme={loader.presentationTheme}
			onthemechange={(next) => {
				loader.presentationTheme = next;
				loader.colorScheme = next.colorScheme;
			}}
			slides={vm.displaySlides}
			canvasSize={loader.canvasSize}
			mediaDataUrls={loader.mediaDataUrls}
			current={viewer.current}
			onselect={(index) => viewer.goTo(index)}
			chromeUi={vm.chromeUi}
			onheaderfooter={() => (vm.parityUi.headerFooterOpen = true)}
		/>
	{/if}
	{#if
		vm.chromeVisible &&
		vm.chromeUi.accessibilityOpen &&
		customization.isPanelVisible('accessibilityPane')
	}
		<AccessibilityPane
			floating
			slides={vm.displaySlides}
			onnavigate={(slideIndex, elementId) => {
				viewer.goTo(slideIndex);
				if (elementId) {
					editor.select(elementId);
				}
			}}
			onclose={() => (vm.chromeUi.accessibilityOpen = false)}
		/>
	{/if}
	{#if showToolbar && vm.chromeVisible && customization.isPanelVisible('statusBar')}
		<ViewerStatusBar
			{vm}
			{showNotes}
			{hiddenActions}
			collaboration={resolveCollaborationConfig(props.collaboration)}
		/>
	{/if}
	<CollaborationChrome
		{collab}
		{dialogs}
		shareDefaults={props.shareDefaults}
		showOverlay={collab.active && vm.chromeVisible}
	/>
	{#if aiAssistant && vm.ai.panelOpen && vm.chromeVisible}
		<AiDock
			bridge={vm.ai.bridge}
			config={aiAssistant.config}
			loadPanel={aiAssistant.panel}
			aiPanel={vm.ai.panel}
			onclose={() => (vm.ai.panelOpen = false)}
		/>
	{/if}
</div>

<style>
	.pptx-svelte-viewer {
		font-family: var(--pptx-font, var(--office-font, system-ui, sans-serif));
		position: relative;
		display: flex;
		flex-direction: column;
		width: 100%;
		height: 100%;
		min-height: 240px;
		/* Text autosizing: the viewer scales the whole slide as one unit, so a
		 * mobile browser must not inflate the glyphs alone (it changes wrapping
		 * and clips text). Mirrors the React `theme.css` rule. */
		-webkit-text-size-adjust: none;
		text-size-adjust: none;
		background: var(--pptx-background, var(--office-background, #ffffff));
		color: var(--pptx-foreground, var(--office-foreground, #1f2937));
		outline: none;
		overflow: hidden;
		/* Own stacking context: the slide's selection handles and overlays (z-index 57 to 61)
		 * stay below the phone sheets and whatever the host page stacks above the viewer. */
		isolation: isolate;
	}

	.pptx-svelte-fullscreen {
		background: #000;
		/* A running show never scrolls sideways: `clip` is no scroll container, so
		 * focusing a show control cannot shift the show off screen. */
		overflow: clip;
	}
</style>
