import type { RibbonAddInCommandDetail, RibbonAddInTab } from '../../ribbon/index';
import type { CollaborationState } from '../../collab/index';
import type {
	CloudFileProvider,
	DocumentLiveConnection,
	DocumentStorage,
	FileCommandDetail,
	VisioFileCommand,
} from '../../embedding/index';
import type { VisioCollaborationOptions } from './collab-options';
import type { VisioDocument } from '../index';
import type { VisioCustomization } from './customization';
import type { VisioThemeColors, VisioThemeMode } from './theme';

export interface ViewerProperties {
	/** The inverse of `readOnly`; false makes the drawing read-only. Default true. */
	canEdit?: boolean;
	/** Makes the drawing read-only (default false). True wins over `canEdit`. */
	readOnly?: boolean;
	/**
	 * Interface language, such as `fr` or `zh-CN`. Empty lets the viewer choose: the language picked
	 * in File > Options, then `lang`, the page's language and the browser's.
	 */
	locale?: string;
	document: VisioDocument | null;
	pageIndex: number;
	zoom: number;
	showToolbar: boolean;
	/** Tabs the host adds after Help, as an Office add-in does. */
	ribbonAddIns: readonly RibbonAddInTab[];
	/** Shares the open drawing in a room while set; null leaves it (the shared embedding contract). */
	collaboration: VisioCollaborationOptions | null;
	/**
	 * Host-owned storage: File > Save hands the drawing to `storage.save()` instead of downloading
	 * a copy, File > Open asks `storage.open()` when it has one, and AutoRecover keeps its copies
	 * through the storage's recovery methods instead of IndexedDB. null restores the defaults.
	 */
	storage: DocumentStorage | null;
	/**
	 * Cloud places for File > Open (OneDrive, or a host's own): This device plus one place per
	 * provider listing `.vsdx` drawings. A drawing opened there is read-only when the file is, and
	 * saves through its own storage until another drawing loads. An empty array restores the plain
	 * Open page.
	 */
	fileProviders: readonly CloudFileProvider[];
	/**
	 * Capabilities, host File tab pages and host menu commands (the shared embedding contract of
	 * `ooxml-core/embedding`); null restores the defaults.
	 */
	customization: VisioCustomization | null;
	/**
	 * Light or dark for this viewer alone (a scoped `data-office-theme`); `auto`, the default,
	 * inherits the enclosing Office theme and then the OS. Never changes the drawing.
	 */
	theme: VisioThemeMode;
	/** `--vv-*` colour overrides applied inline on the viewer; null or `{}` removes them. */
	themeColors: VisioThemeColors | null;
}
/** What the host may do with the drawing: `view` also covers legacy, source-less files. */
export type VisioViewerMode = 'edit' | 'view';
/** A page-scoped shape identity. Omitted pageId means the currently displayed page. */
export interface VisioShapeSelection {
	readonly id: string;
	readonly name: string;
	readonly pageId?: string;
}
/** `LiveStatus` of `ooxml-ui`: the state of live changes, the same for every editor. */
export interface ViewerLiveStatus {
	/**
	 * `live`: everything is stored and shown; `pending`: edits wait for a pause; `locked`: the file is
	 * in use elsewhere, as in Office; `conflict`: File > Save asks which version to take; `offline`: it
	 * is tried again; `off`: AutoSave is off for this drawing.
	 */
	readonly state:
		| 'live'
		| 'pending'
		| 'receiving'
		| 'saving'
		| 'locked'
		| 'conflict'
		| 'offline'
		| 'off';
	readonly connection: DocumentLiveConnection;
	/** How many versions by others were shown since the drawing was opened. */
	readonly received: number;
	/** A newer version is kept back, as PowerPoint does during a slide show. Always false here. */
	readonly waiting: boolean;
}
export interface ViewerEvents {
	'document-load': VisioDocument;
	'document-change': {
		document: VisioDocument;
		dirty: boolean;
		kind: 'edit' | 'undo' | 'redo' | 'remote' | 'save';
	};
	'document-error': Error;
	/** Unsaved changes appeared or were saved (or undone back to the saved point). */
	'dirty-change': boolean;
	/**
	 * The drawing became editable or read-only: host permission (`canEdit`, `readOnly`,
	 * `customization`), a collaboration `viewer` role, a read-only file, or a source-less format.
	 */
	'mode-change': VisioViewerMode;
	'page-change': number;
	'zoom-change': number;
	'shape-select': VisioShapeSelection | null;
	/** Ordered immutable selection; the first entry is the primary selectedShape. */
	'selection-change': readonly VisioShapeSelection[];
	/** A command of a host tab (`ribbonAddIns`) was chosen. */
	'office-ribbon-add-in': RibbonAddInCommandDetail;
	/** Sharing started, stopped or its status, sync or people changed. */
	'collaboration-change': CollaborationState;
	/**
	 * The changes others store are shown while the drawing is open and its own are saved by
	 * themselves: how that goes, after every change of it. Only for a storage that offers it (`live`).
	 */
	'live-status': ViewerLiveStatus;
	/**
	 * Cancelable: New, Open and Save announce themselves first. Call `preventDefault()` on the
	 * event (or return `false` from the binding callback) to handle the command yourself.
	 */
	'file-command': FileCommandDetail<VisioFileCommand>;
}
/**
 * Binding callbacks. A `file-command` callback that returns `false` cancels the command (a
 * function returning a boolean is assignable to these void-returning types).
 */
export type ViewerCallbacks = {
	[K in keyof ViewerEvents]?: (detail: ViewerEvents[K]) => void;
};
export const propertyKeys = [
	'canEdit',
	'readOnly',
	'locale',
	'document',
	'pageIndex',
	'zoom',
	'showToolbar',
	'ribbonAddIns',
	'collaboration',
	'storage',
	'fileProviders',
	'customization',
	'theme',
	'themeColors',
] as const satisfies readonly (keyof ViewerProperties)[];
export const eventKeys = [
	'document-load',
	'document-change',
	'document-error',
	'dirty-change',
	'mode-change',
	'page-change',
	'zoom-change',
	'shape-select',
	'selection-change',
	'office-ribbon-add-in',
	'collaboration-change',
	'live-status',
	'file-command',
] as const satisfies readonly (keyof ViewerEvents)[];
// Adding a contract member must also update the inventories used by every adapter.
const allProperties: Record<
	Exclude<keyof ViewerProperties, (typeof propertyKeys)[number]>,
	never
> = {};
const allEvents: Record<Exclude<keyof ViewerEvents, (typeof eventKeys)[number]>, never> = {};
void allProperties;
void allEvents;
export type VsdxSource = ArrayBuffer | Uint8Array | Blob;
export interface ViewerOptions extends Partial<ViewerProperties> {
	events?: ViewerCallbacks;
}
