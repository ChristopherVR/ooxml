import {
	describeFontEmbedding,
	isMobileViewport,
	NotesEquationDialog,
	signatureStatusView,
	toggleCaptions,
} from 'ooxml-ui/pptx';
/**
 * useViewerDialogs: Dialog open/close state, mode switching with annotation
 * check, master view, custom shows, guide, slide-show settings, password,
 * accessibility check, font embedding, and misc UI flags.
 */
import type { MasterViewTab } from 'pptx-viewer-core';
import type { PptxPresentationProperties } from 'pptx-viewer-core';
import { useState, useCallback, useMemo, useRef, useEffect } from 'react';

import { useDialogCustomShows } from './useDialogCustomShows';
import type { UseViewerDialogsInput, ViewerDialogsResult } from './viewer-dialog-types';

/** Coarse-pointer (touch) check, mirroring useIsMobile. */
function viewportIsTouch(): boolean {
	if (typeof window === 'undefined') {
		return false;
	}
	return 'ontouchstart' in window || navigator.maxTouchPoints > 0;
}

export type { UseViewerDialogsInput, ViewerDialogsResult } from './viewer-dialog-types';

export function useViewerDialogs(input: UseViewerDialogsInput): ViewerDialogsResult {
	const {
		mode,
		activeSlide,
		canvasSize,
		containerRef,
		hasEquationDialog = true,
		customShows,
		activeCustomShowId,
		setCustomShows,
		setSlides,
		setActiveCustomShowId,
		setGuides,
		setPresentationProperties,
		setIsAccessibilityPanelOpen,
		setMode,
		setPreMasterMode,
		setMasterViewTab,
		setActiveMasterIndex,
		setActiveLayoutIndex,
		setSelectedElementId,
		setSelectedElementIds,
		preMasterMode,
		signatures,
		isDirty,
		history,
		embeddedFontFamilies,
	} = input;

	// ── Dialog states ─────────────────────────────────────────────────
	const [isSmartArtDialogOpen, setIsSmartArtDialogOpen] = useState(false);
	const [isChartDialogOpen, setIsChartDialogOpen] = useState(false);
	const [isEquationDialogOpen, setIsEquationDialogOpen] = useState(false);
	const [isHyperlinkDialogOpen, setIsHyperlinkDialogOpen] = useState(false);
	const [isPasswordDialogOpen, setIsPasswordDialogOpen] = useState(false);
	const [isDocPropsDialogOpen, setIsDocPropsDialogOpen] = useState(false);
	const [isFontEmbeddingOpen, setIsFontEmbeddingOpen] = useState(false);
	const [isDigitalSigDialogOpen, setIsDigitalSigDialogOpen] = useState(false);
	const [isSignatureStrippedDialogOpen, setIsSignatureStrippedDialogOpen] = useState(false);
	const signatureStripAcknowledgedRef = useRef(false);
	const [isSetUpSlideShowOpen, setIsSetUpSlideShowOpen] = useState(false);
	const [isCustomShowsOpen, setIsCustomShowsOpen] = useState(false);
	const [isBroadcastDialogOpen, setIsBroadcastDialogOpen] = useState(false);
	const [isPasswordProtected, setIsPasswordProtected] = useState(false);
	const [presentationPassword, setPresentationPassword] = useState<string | null>(null);
	const [editingEquationOmml, setEditingEquationOmml] = useState<Record<string, unknown> | null>(
		null,
	);
	/** What the equation dialog answers goes into the speaker notes when they asked for it. */
	const [notesEquations] = useState(() => new NotesEquationDialog());
	// On every render: the root is another element once the presentation has loaded.
	useEffect(() => {
		// The Notes Page lies beside the measured container, in the viewer around both.
		const root = containerRef.current?.closest('[data-pptx-viewer]') ?? containerRef.current;
		return root
			? notesEquations.attach(root, (omml) => {
					if (hasEquationDialog) {
						setEditingEquationOmml(omml ?? null);
						setIsEquationDialogOpen(true);
					}
					return hasEquationDialog;
				})
			: undefined;
	});
	// ── Font embedding ────────────────────────────────────────────────
	// Keyed on the joined family list because the caller rebuilds the array
	// every render; the descriptor only has to change when the DECK does.
	const embeddedFontKey = (embeddedFontFamilies ?? []).join('\u0000');
	const fontEmbedding = useMemo(
		() => describeFontEmbedding(embeddedFontKey ? embeddedFontKey.split('\u0000') : []),
		[embeddedFontKey],
	);
	/**
	 * The toggle has to START in the position that describes what save would do
	 * right now, which for a deck that arrived with embedded fonts is ON: core
	 * re-embeds them by default. Hardcoding `false` here (which is what shipped)
	 * meant that the moment the flag was wired to a save option it would have
	 * stripped the fonts of every deck that had them.
	 *
	 * Reset during render (not an effect) when the deck's font key changes, per
	 * the "adjusting state when a prop changes" pattern: the toggle must still
	 * accept a user override in between deck loads.
	 */
	const [embedFontsEnabled, setEmbedFontsEnabled] = useState(fontEmbedding.initialEnabled);
	const [embedFontsKey, setEmbedFontsKey] = useState(embeddedFontKey);
	if (embeddedFontKey !== embedFontsKey) {
		setEmbedFontsKey(embeddedFontKey);
		setEmbedFontsEnabled(fontEmbedding.initialEnabled);
	}

	// ── Narrow viewport ───────────────────────────────────────────────
	// Driven by the BROWSER viewport, not the embedding container: a host
	// that renders the viewer inside a narrow sidebar or split pane must not
	// switch dialogs to their mobile full-screen/bottom-sheet presentation,
	// since the browser window itself is still a full desktop viewport.
	// Mirrors useIsMobile's chrome breakpoint (see `deriveViewportBreakpoints`
	// in pptx-viewer-shared).
	const [isNarrowViewport, setIsNarrowViewport] = useState(() =>
		typeof window !== 'undefined'
			? isMobileViewport(window.innerWidth, window.innerHeight, viewportIsTouch())
			: false,
	);
	useEffect(() => {
		const handleWindow = () =>
			setIsNarrowViewport(
				isMobileViewport(window.innerWidth, window.innerHeight, viewportIsTouch()),
			);
		window.addEventListener('resize', handleWindow);
		return () => window.removeEventListener('resize', handleWindow);
	}, []);

	// ── Signature strip warning ───────────────────────────────────────
	// Any signature part, verified or not, is removed by saving an edit. `present` does not
	// depend on the language, so no locale is passed.
	const signaturesPresent = useMemo(
		() => signatureStatusView(signatures, undefined).present,
		[signatures],
	);
	useEffect(() => {
		if (isDirty && signaturesPresent && !signatureStripAcknowledgedRef.current) {
			setIsSignatureStrippedDialogOpen(true);
		}
	}, [isDirty, signaturesPresent]);

	// ── Master view ───────────────────────────────────────────────────
	const handleEnterMasterView = useCallback(
		(tab: MasterViewTab = 'slides') => {
			setPreMasterMode(mode === 'master' ? 'edit' : mode);
			setMode('master');
			setMasterViewTab(tab);
			setActiveMasterIndex(0);
			setActiveLayoutIndex(null);
			setSelectedElementId(null);
			setSelectedElementIds([]);
		},
		[
			setMasterViewTab,
			mode,
			setPreMasterMode,
			setMode,
			setActiveMasterIndex,
			setActiveLayoutIndex,
			setSelectedElementId,
			setSelectedElementIds,
		],
	);

	const handleCloseMasterView = useCallback(() => {
		setMode(preMasterMode);
		setSelectedElementId(null);
		setSelectedElementIds([]);
	}, [preMasterMode, setMode, setSelectedElementId, setSelectedElementIds]);

	const handleSelectMaster = useCallback(
		(index: number) => {
			setActiveMasterIndex(index);
			setActiveLayoutIndex(null);
			setSelectedElementId(null);
			setSelectedElementIds([]);
		},
		[setActiveMasterIndex, setActiveLayoutIndex, setSelectedElementId, setSelectedElementIds],
	);

	const handleSelectLayout = useCallback(
		(masterIndex: number, layoutIndex: number) => {
			setActiveMasterIndex(masterIndex);
			setActiveLayoutIndex(layoutIndex);
			setSelectedElementId(null);
			setSelectedElementIds([]);
		},
		[setActiveMasterIndex, setActiveLayoutIndex, setSelectedElementId, setSelectedElementIds],
	);

	// ── Guides ────────────────────────────────────────────────────────
	const handleAddGuide = (axis: 'h' | 'v') => {
		const position = axis === 'h' ? canvasSize.height / 2 : canvasSize.width / 2;
		setGuides((prev) => [
			...prev,
			{
				id: `guide-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
				axis,
				position,
			},
		]);
	};

	// ── Custom shows (extracted sub-hook) ──────────────────────────────
	const customShowHandlers = useDialogCustomShows({
		activeSlide,
		customShows,
		activeCustomShowId,
		setCustomShows,
		setActiveCustomShowId,
		history,
		setSlides,
	});

	// ── Slide show settings ───────────────────────────────────────────
	const handleSaveSlideShowSettings = useCallback(
		(props: PptxPresentationProperties) => {
			setPresentationProperties(props);
			history.markDirty();
		},
		[setPresentationProperties, history],
	);

	const handleToggleSubtitles = useCallback(() => {
		// The file does not hold this setting, so there is nothing to save.
		setPresentationProperties((prev) => toggleCaptions(prev));
	}, [setPresentationProperties]);

	// ── Password ──────────────────────────────────────────────────────
	const handleSetPassword = useCallback((password: string) => {
		setPresentationPassword(password);
		setIsPasswordProtected(true);
	}, []);
	const handleRemovePassword = useCallback(() => {
		setPresentationPassword(null);
		setIsPasswordProtected(false);
	}, []);

	// ── Accessibility ─────────────────────────────────────────────────
	const handleRunAccessibilityCheck = () => setIsAccessibilityPanelOpen(true);

	return {
		isSmartArtDialogOpen,
		setIsSmartArtDialogOpen,
		isChartDialogOpen,
		setIsChartDialogOpen,
		isEquationDialogOpen,
		setIsEquationDialogOpen,
		isHyperlinkDialogOpen,
		setIsHyperlinkDialogOpen,
		isPasswordDialogOpen,
		setIsPasswordDialogOpen,
		isDocPropsDialogOpen,
		setIsDocPropsDialogOpen,
		isFontEmbeddingOpen,
		setIsFontEmbeddingOpen,
		isDigitalSigDialogOpen,
		setIsDigitalSigDialogOpen,
		isSignatureStrippedDialogOpen,
		setIsSignatureStrippedDialogOpen,
		isSetUpSlideShowOpen,
		setIsSetUpSlideShowOpen,
		isCustomShowsOpen,
		setIsCustomShowsOpen,
		isBroadcastDialogOpen,
		setIsBroadcastDialogOpen,
		isPasswordProtected,
		presentationPassword,
		editingEquationOmml,
		setEditingEquationOmml,
		notesEquations,
		embedFontsEnabled,
		setEmbedFontsEnabled,
		fontEmbedding,
		isNarrowViewport,
		handleEnterMasterView,
		handleCloseMasterView,
		handleSelectMaster,
		handleSelectLayout,
		handleAddGuide,
		...customShowHandlers,
		handleSaveSlideShowSettings,
		handleToggleSubtitles,
		handleSetPassword,
		handleRemovePassword,
		handleRunAccessibilityCheck,
	};
}
