/**
 * Headless controllers: framework-free state owners that every binding adapts
 * with one generic store adapter. See `./controller` for the convention.
 *
 * @module render/controller
 */
export { createControllerStore } from './controller';
export type { ControllerStore, PptxController } from './controller';
export {
	createRibbonDisplayController,
	RIBBON_AUTO_COLLAPSE_MEDIA,
} from './ribbon-display-controller';
export type {
	RibbonDisplayController,
	RibbonDisplayControllerOptions,
	RibbonDisplayKey,
	RibbonDisplayState,
} from './ribbon-display-controller';
export { createEditorHistoryController, MASTER_UNDO_IN_ROOM } from './history-controller';
export { restorableSelection } from './history-selection';
export type { HistorySelection } from './history-selection';
export type {
	EditorHistoryController,
	EditorHistoryControllerOptions,
	EditorHistoryState,
	HistoryStepResult,
} from './history-controller';
export {
	bindCollaborationHistory,
	collaborationHistoryReady,
	createCollaborationHistory,
} from './collaboration-history';
export type {
	CollaborationHistory,
	CollaborationHistoryReadiness,
	CollaborationHistoryState,
	CollaborationHistoryTarget,
} from './collaboration-history';
export { createAutosaveController } from './autosave-controller';
export type {
	AutosaveController,
	AutosaveControllerDeps,
	AutosaveControllerState,
	AutosaveEngineActivation,
	AutosaveTimers,
	PptxAutosaveStatus,
	PptxAutosaveStatusKind,
} from './autosave-controller';
export { createAutosaveRecoveryController } from './autosave-recovery-controller';
export type {
	AutosaveRecoveryCheckInput,
	AutosaveRecoveryController,
	AutosaveRecoveryControllerDeps,
	AutosaveRecoveryState,
} from './autosave-recovery-controller';
export { createCollaborationSessionController } from './collaboration-session-controller';
export type {
	CollaborationSessionController,
	CollaborationSessionControllerDeps,
	CollaborationSessionState,
	CollaborationSessionTimers,
} from './collaboration-session-controller';
export { createAiAssistantRegistry } from './ai-assistant';
export type {
	AiAssistantRegistry,
	AiAssistantRegistryOptions,
	PptxAiAssistant,
	ResolveAiAssistantOptions,
	ResolvedAiAssistant,
} from './ai-assistant';
export { createCustomShowsController } from './custom-shows-controller';
export type {
	CustomShowsController,
	CustomShowsDialogView,
	CustomShowsResult,
	CustomShowsSlideRow,
	CustomShowsState,
} from './custom-shows-controller';
export {
	SAVE_PROGRESS_TEXT_KEYS,
	createSaveProgressController,
	withSaveProgress,
	saveProgressStatus,
} from './save-progress-controller';
export type {
	SaveProgressController,
	SaveProgressState,
	SaveProgressStatus,
} from './save-progress-controller';
export { createCoachController } from './coach-controller';
export type { CoachController, CoachHost } from './coach-controller';
export { createNarrationController } from './narration-controller';
export type { NarrationController, NarrationHost, NarrationStart } from './narration-controller';
export { createDesignerController } from './designer-controller';
export type {
	DesignerController,
	DesignerHost,
	DesignerNeighbour,
	DesignerState,
	DesignerView,
} from './designer-controller';
export { createLiveDocumentController, titleBarLiveView } from './live-document-controller';
export type {
	LiveDeckFields,
	LiveDeckHost,
	LiveDeckStep,
	LiveDeckUpdate,
	LiveDocumentController,
	LiveDocumentHost,
	LiveDocumentState,
	LiveDocumentView,
	LiveShowSource,
	LiveShowView,
	LiveSlideShow,
	LiveState,
	LiveStatus,
	OpenDeckFields,
	RewrittenStep,
	RunningShow,
	ShowDeckChange,
	TitleBarLiveView,
} from './live-document-controller';
export { watchLiveShow } from './live-show';
export { createSaveRevisionController } from './save-revision';
export type {
	PptxSaveAcknowledgement,
	PptxSaveSnapshot,
	SaveRevisionController,
	SaveRevisionControllerDeps,
} from './save-revision';
export { createFormatPaneController, formatSectionOpen } from './format-pane-controller';
export type {
	FormatPaneController,
	FormatPaneControllerDeps,
	FormatPaneRequest,
	FormatPaneReveal,
	FormatPaneState,
} from './format-pane-controller';
export { createPresentationRehearsalController } from './presentation-rehearsal-controller';
export type {
	PresentationRehearsalController,
	PresentationRehearsalControllerOptions,
	PresentationRehearsalState,
	RehearsalTimers,
} from './presentation-rehearsal-controller';
export {
	applyPresentationInk,
	createPresentationInkController,
	presentationInkBySlide,
	presentationInkOnSlide,
	presentationInkSlideCount,
	PRESENTATION_ERASER_RADIUS,
	PRESENTATION_HIGHLIGHTER_COLOR,
	PRESENTATION_HIGHLIGHTER_OPACITY,
	PRESENTATION_HIGHLIGHTER_WIDTH,
	PRESENTATION_PEN_COLOR,
	PRESENTATION_PEN_WIDTH,
} from './presentation-ink-controller';
export type {
	PresentationAnnotationStroke,
	PresentationInkController,
	PresentationInkControllerOptions,
	PresentationInkState,
	PresentationInkTimers,
} from './presentation-ink-controller';
export { COMMENT_READ_OFF, createCommentReadController } from './comment-read-controller';
export { createOleContentController } from './ole-content-controller';
export type {
	OleContent,
	OleContentCommit,
	OleContentController,
	OleContentState,
} from './ole-content-controller';
export { createViewerCommentRead } from './comment-read-viewer';
export type { SlideChange, SlideChangesState } from './slide-changes-controller';
export type { ViewerCommentReadDeps } from './comment-read-viewer';
export type {
	CommentReadController,
	CommentReadControllerDeps,
	CommentReadSettings,
	CommentReadSlide,
	CommentReadState,
} from './comment-read-controller';
export {
	createCommentsPanelController,
	findCommentInThread,
	INITIAL_COMMENTS_PANEL_STATE,
	replaceSlideComments,
} from './comments-panel-controller';
export type {
	CommentsPanelController,
	CommentsPanelControllerDeps,
	CommentsPanelState,
} from './comments-panel-controller';
export { createFindReplaceController } from './find-replace-controller';
export type {
	FindReplaceController,
	FindReplaceControllerState,
	FindReplaceMode,
} from './find-replace-controller';
export {
	createSelectionPaneController,
	formatSelectionPaneLabel,
	SELECTION_PANE_TYPE_KEYS,
	selectionPaneLabel,
	selectionPaneRows,
} from './selection-pane-controller';
export type {
	SelectionPaneController,
	SelectionPaneControllerDeps,
	SelectionPaneLabel,
	SelectionPaneRow,
	SelectionPaneState,
} from './selection-pane-controller';
export { createSlideRailController, slideRailMenuEntries } from './slide-rail-controller';
export type {
	SlideRailClick,
	SlideRailCommands,
	SlideRailController,
	SlideRailControllerDeps,
	SlideRailMenuState,
	SlideRailState,
} from './slide-rail-controller';
export { createSlideSorterController, slideSorterView } from './slide-sorter-controller';
export type {
	SlideSorterClickModifiers,
	SlideSorterCommand,
	SlideSorterController,
	SlideSorterControllerDeps,
	SlideSorterControllerOptions,
	SlideSorterControllerState,
	SlideSorterKeyEvent,
	SlideSorterMenuState,
	SlideSorterOperation,
	SlideSorterView,
	SlideSorterViewOptions,
} from './slide-sorter-controller';
export { createPresenterSessionController } from './presenter-session-controller';
export type {
	PreparedAudienceDeck,
	PresenterSessionChannel,
	PresenterSessionController,
	PresenterSessionControllerDeps,
	PresenterSessionRole,
	PresenterSessionState,
} from './presenter-session-controller';
export type { DeckSlideIds } from './presenter-deck-refresh';
export {
	createDefaultPresenterChannel,
	deferredPresenterSessionHostDeps,
	deferredSessionDecks,
	hostAudienceDeckSession,
	loadPresenterSessionDeck,
	PresenterSessionHandoffError,
	presenterSessionHostDeps,
} from './presenter-session-host';
export type {
	PptxPresenterSessionOptions,
	PresenterSessionDeckContext,
	PresenterSessionHandoffStage,
} from './presenter-session-host';
export {
	createProgressiveDeckController,
	decideProgressiveOperation,
	fillPendingSlides,
	isMissingSlide,
	isPendingSlide,
	markMissingSlides,
	pendingSlide,
	pendingSlideIndex,
	pendingSlidesIntact,
	settlePendingSlides,
	progressiveSearchScope,
	progressiveShowStep,
	runDeckCommand,
} from './progressive-deck-controller';
export type {
	PendingSlideOutline,
	ProgressiveDeckController,
	ProgressiveDeckState,
	ProgressiveDecision,
	ProgressiveOperation,
	WhenCompleteOptions,
} from './progressive-deck-controller';
