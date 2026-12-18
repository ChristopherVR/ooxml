import { createEditorAssistant, type EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { createEditorCollaboration } from 'ooxml-ui/bindings/collaboration';
import type { VisioCollaborationOptions } from 'ooxml-ui/visio';

/**
 * Collaboration for a page's own Share button and people list, without a framework. Point it at a
 * viewer with `follow` (what `createVisioViewer` or `mountViewer` returned, or a `<visio-viewer>`
 * element), read it with `subscribe` and `getSnapshot`, and call `release` when the page is done;
 * that does not leave the room, `leave` does. The viewer's `collaboration` property wins. To join
 * again in a viewer mounted later, `follow` that one; before removing a bare element or a
 * `mountViewer` binding, call `follow(null)`.
 *
 * ```ts
 * const sharing = createVisioCollaboration();
 * sharing.follow(document.querySelector('visio-viewer'));
 * sharing.subscribe(() => render(sharing.getSnapshot()));
 * sharing.join({ roomId: 'plan' });
 * ```
 */
export const createVisioCollaboration = () =>
	createEditorCollaboration<VisioCollaborationOptions>();

/**
 * Bring your own assistant, without a framework: point it at a viewer with `follow`, send
 * `describe()` to your model, hand each tool call to `call` and show `getSnapshot().pending`, where
 * every edit waits for `approve` or `reject`. It makes no network request. An approved edit loads
 * the drawing again, so undo history is lost. `release` rejects what is pending.
 */
export const createVisioAssistant = (options?: EditorAssistantOptions) =>
	createEditorAssistant('visio', options);

export * from './features';
export { mountViewer, eventKeys, propertyKeys } from './common';
export {
	createVisioViewer,
	type VisioViewerCallbacks,
	type VisioViewerInstance,
	type VisioViewerOptions,
} from './vanilla-viewer';
export type {
	MountedViewer,
	ViewerHandle,
	ViewerProps,
	ViewerOptions,
	ViewerCallbacks,
	ViewerEvents,
	VisioShapeSelection,
	CreateVsdxOptions,
	VsdxSource,
	ViewerEditState,
	VsdxExportResult,
	RibbonAddInCommand,
	RibbonAddInGroup,
	RibbonAddInTab,
	FontUrlSource,
	HostFont,
	HostFontsOption,
	ViewerState,
	VisioViewerMode,
	VisioThemeMode,
	VisioThemeColors,
	DiagramActions,
	DiagramActionId,
	DiagramActionState,
	DiagramActionFailureCode,
} from './common';
export { createViewerBuildingBlocks, type VanillaBuildingBlocks } from './vanilla-building-blocks';
export type {
	BuildingBlockOptions,
	BuildingBlockHostCallbacks,
	DiagramToolbarProps,
	ToolbarGroupId,
} from './vanilla-building-blocks';
