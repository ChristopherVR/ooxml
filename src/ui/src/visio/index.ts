export { ViewerController, type ViewerState } from './controller';
export type { TextEditOutcome, TextEditIdentity, TextEditCommitter } from './text-edit-outcome';
export {
	mountDiagramCanvas,
	fitDiagramCanvas,
	mountDiagramInspector,
	mountDiagramShapes,
	diagramToolbarProps,
	diagramMode,
	DIAGRAM_DRAW_TOOLS,
	DIAGRAM_OBJECT_TOOLS,
	DIAGRAM_TOOLS,
	type DiagramToolbarProps,
	type DiagramToolbarLabels,
	type DiagramToolbarHostCallbacks,
	type DiagramMode,
	type DiagramToolSummary,
	type DiagramTool,
	type DiagramDrawTool,
	type DiagramObjectTool,
	describeDiagramActions,
	type DiagramActionFailureCode,
	type DiagramActionId,
	type DiagramActionState,
	type DiagramActions,
} from './building-blocks';
export type { CreateVsdxOptions, VisioPackageLimits } from 'ooxml-core/visio';
export type { ViewerClipboardState, ViewerClipboardToken } from './clipboard-capture';
export { mountViewer, type MountedViewer } from './binding';
export type { VisioCollaborationOptions, VisioCollaborationState } from './collaboration-types';
export type { LiveState, LiveStatus } from '../files/live-document';
export { VisioViewerElement, registerVisioViewer } from './viewer-element';
export { VISIO_CAPABILITY_IDS } from 'ooxml-core/visio/ui';
export type {
	VisioBackstagePage,
	VisioCapabilities,
	VisioCapabilityId,
	VisioCustomization,
	VisioMenuCommand,
	VisioMenuContext,
	VisioRegionContext,
	VisioRegionRenderer,
} from 'ooxml-core/visio/ui';
export { renderPage, type RenderResult, type RenderOptions } from './render-svg';
// A drawing's charts draw once the chart painter has loaded: `renderPage` callers wait for this.
export { prepareVisioCharts } from './chart-painter';
export {
	exportPageSvg,
	MAX_SVG_EXPORT_BYTES,
	type SvgExportOptions,
	type SvgExportResult,
} from './export-svg';
export {
	createPrintSnapshot,
	PRINT_SNAPSHOT_LIMITS,
	type PrintSnapshot,
	type PrintSnapshotPage,
	type PrintSnapshotOptions,
	type PrintSnapshotLimits,
	type PrintSnapshotUsage,
	type CurrentPagePrintSnapshotOptions,
} from './print-snapshot';
export {
	eventKeys,
	type ViewerEvents,
	type ViewerCallbacks,
	type VsdxSource,
	type VisioShapeSelection,
	type VisioViewerMode,
	type VisioThemeMode,
	type VisioThemeColors,
	VISIO_THEME_COLOR_KEYS,
} from 'ooxml-core/visio/ui';
// The core contract plus the element's load limits and host fonts.
export { propertyKeys, type ViewerProperties, type ViewerOptions } from './viewer-properties';
export type { VisioDocument, VisioPage, VisioShape, VisioDiagnostic } from 'ooxml-core/visio';

export { createWorkerParser, type CancellableParser } from './worker-parser';

export { compatibilityNotes, compatibilityText, type CompatibilityNote } from 'ooxml-core/visio/ui';

export {
	TEXT_SEARCH_LIMITS,
	type TextSearchResult,
	type TextSearchState,
} from 'ooxml-core/visio/ui';

export { VIEWER_LAYER_LIMITS, type LayerVisibilityOverride } from './viewer-layers';

export type { ViewerEditState, VsdxExportResult } from 'ooxml-core/visio/ui';

export type { VisioEdit, VisioGeometryEdit } from 'ooxml-core/visio';

/** The built-in demo document, for the demo and tests. */
export { demoDocument } from 'ooxml-core/visio/ui';
export {
	RIBBON_ADD_IN_EVENT,
	type OfficeRibbonAddInEvent,
	type RibbonAddInCommand,
	type RibbonAddInCommandDetail,
	type RibbonAddInGroup,
	type RibbonAddInTab,
} from '../ribbon/add-in-tabs';
// The host `fonts` option every product takes (font files registered before the first layout).
export type { FontUrlSource, HostFont, HostFontsOption } from '../fonts/host-font-keys';
