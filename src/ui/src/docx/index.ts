import { provideDocxCollaborationStack } from './collaboration-loader';
import { docxCollaborationStack } from './collaboration-stack';

// `ooxml-ui/docx` keeps `startCollaboration` and `startYjsCollaboration` synchronous, as they
// always were: the collaboration stack loads with it. `ooxml-ui/docx/editor` is the same editor
// without it, for hosts that load it on the first share (`prepareDocxCollaboration`).
provideDocxCollaborationStack(docxCollaborationStack);

export { DocxEditorElement, registerDocxEditor } from './component';
export { prepareDocxCollaboration } from './collaboration-loader';
export type { MailMergeEmailMessage, MailMergeEmailProvider } from './mailings/email-provider';
export type { OnlineVideoSearchProvider, OnlineVideoSearchResult } from './online-video-search';
export type { WordBuildingBlocksStore } from './building-blocks-shared';
export type { WordFieldFileRequest, WordFieldFileSource } from './included-files';
export { createYouTubeVideoSearch, type YouTubeVideoSearchOptions } from './online-video-youtube';
export type {
	WordAlignment,
	WordListChoice,
	WordListState,
	WordToolbarProps,
} from './building-blocks';
export type { WordNavigationProps, WordStatusProps } from './building-blocks-status';
export { DOCUMENT_VIEWS, isDocumentView, type DocumentView } from './document-views';
export type { ReadAloudIssue, ReadAloudStart } from './building-blocks-read-aloud';
export type {
	FindReplaceRequest,
	HyperlinkRequest,
	ImagePickerRequest,
	SurfaceHostActions,
} from './building-blocks-actions';
export type { FindScope, SearchStatus, SearchStoryInfo } from './search-controller';
export { DOCX_EDITOR_EVENTS } from './events';
export type { RibbonAction } from './ribbon';
export type { DocxTextRange } from './text-focus';
export {
	RIBBON_ACTION_IDS,
	RIBBON_ACTION_LABELS,
	normalizeRibbonActions,
	isRibbonActionId,
} from 'ooxml-core/docx/ui';
export type { LegacyRibbonLabel, RibbonActionId, RibbonActionInput } from 'ooxml-core/docx/ui';
export type {
	DocxDecoration,
	DocxFieldShading,
	DocxRevealTarget,
	DocxRunPosition,
	DocxSelectionRange,
	FieldSelection,
} from 'ooxml-core/docx/ui';
export type { PageChangeDetail } from './page-sync';
export type { FileCommand, FileCommandDetail } from './file-commands';
export { exportDocxPdf } from './pdf/export-pdf-entry';
export type {
	DecodedPicture,
	DocxPdfBookmarks,
	DocxPdfConformance,
	DocxPdfMedia,
	DocxPdfOmittedKind,
	DocxPdfOptions,
	DocxPdfPictureDecoder,
	DocxPdfReport,
	DocxPdfResult,
} from 'ooxml-core/docx/pdf-export';
export type { LiveState, LiveStatus } from '../files/live-document';
export type { EditorPdfOptions } from './pdf/editor-pdf';
export type {
	DocxDocumentLoadDetail,
	DocxEditorEventDetail,
	DocxEditorEventMap,
	DocxEditorEventName,
	DocxEditorMode,
	DocxModeChangeDetail,
} from './events';
export { DOCX_EDITOR_ATTRIBUTES } from './editor-attributes';
export type { DocxEditorAttribute } from './editor-attributes';
export { CollaborationClient, CollaborationAuthority } from 'ooxml-core/docx/ui';
export type {
	CollaborationConfig,
	StepBatch,
	ClientReceiveResult,
	AuthorityResult,
} from 'ooxml-core/docx/ui';
export type { CollaborationAuthorityConfig } from 'ooxml-core/docx/ui';
export type {
	DocxCollaborationOptions,
	DocxCollaborationState,
	DocxCollaborator,
} from './collaboration-types';
export type { WordYjsOptions } from 'ooxml-core/docx/ui';
export { createCollaborationAuthority } from './collaboration-model';
export { PresenceClient, PRESENCE_PALETTE } from './presence';
export type { PresenceMessage, PresenceConfig, PresenceReceiveResult } from './presence';
export { EDITOR_LOCALES, normalizeEditorLocale } from './localization';
export type { EditorLocale, EditorLocaleInput } from './localization';
export { createCollaborationIdGenerator, repairCollaborativeDocumentIds } from 'ooxml-core/docx/ui';
export type { ReviewDisplayMode } from './review-display';
export type { RevisionRange } from './review-commands';
export { lightTheme, darkTheme, themeToCssVars } from 'ooxml-core/docx/ui';
export type { EditorTheme, EditorThemeMode } from 'ooxml-core/docx/ui';
export {
	RIBBON_ADD_IN_EVENT,
	type OfficeRibbonAddInEvent,
	type RibbonAddInCommand,
	type RibbonAddInCommandDetail,
	type RibbonAddInGroup,
	type RibbonAddInTab,
} from '../ribbon/add-in-tabs';
export type { ReadAloudOptions } from './read-aloud-session';
export type {
	WordBackstagePage,
	WordCustomization,
	WordForcedTracking,
	WordMenuCommand,
	WordMenuContext,
	WordRegionContext,
	WordRegionRenderer,
} from './customization';
export { WORD_CAPABILITY_IDS } from 'ooxml-core/docx/ui';
export type { WordCapabilities, WordCapabilityId } from 'ooxml-core/docx/ui';
export type { WordDesignPreferences } from './design-preferences';
// The host `fonts` option every product takes (font files registered before the first layout).
export type { FontUrlSource, HostFont, HostFontsOption } from '../fonts/host-font-keys';
