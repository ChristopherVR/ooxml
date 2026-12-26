/**
 * Lazy access to PowerPoint's built-in SmartArt layout definitions.
 *
 * The library (`ooxml-core/pptx/smartart-layouts`, about 350 KB gzipped) is a separate chunk
 * loaded the first time the layout gallery is built or a command needs it, so a viewer that never
 * uses one never fetches it. Until it has loaded, callers get `undefined`; the layout gallery
 * re-checks on every call, so it picks the library up as soon as it lands. A layout switch waits
 * for it instead (`smartart-layout-switch`), since what it writes is saved.
 *
 * @module render/smartart-builtin-layouts
 */
import type { PptxSmartArtData } from 'ooxml-core/pptx';

type BuiltinLayouts = typeof import('ooxml-core/pptx/smartart-layouts');

let loaded: BuiltinLayouts | undefined;
let loading: Promise<BuiltinLayouts | undefined> | undefined;
let failed = false;

/** Where the library comes from; a test replaces `load` to hold or fail the download. */
export const smartArtLayoutSource = {
	load: (): Promise<BuiltinLayouts> => import('ooxml-core/pptx/smartart-layouts'),
};

/** Forget the library, so a test can load it as a new page would. */
export function resetSmartArtBuiltinLayouts(): void {
	loaded = undefined;
	loading = undefined;
	failed = false;
}

/** Start loading the library (once); resolves with it, or `undefined` when it cannot load. */
export function preloadSmartArtBuiltinLayouts(): Promise<BuiltinLayouts | undefined> {
	if (!loading) {
		failed = false;
		loading = smartArtLayoutSource.load().then(
			(module) => (loaded = module),
			() => {
				failed = true;
				return undefined;
			},
		);
	}
	return loading;
}

/** Load the library for a command that needs it, trying again after an earlier failure. */
export async function requireSmartArtBuiltinLayouts(): Promise<BuiltinLayouts> {
	if (failed) loading = undefined;
	const library = await preloadSmartArtBuiltinLayouts();
	if (library) return library;
	loading = undefined;
	throw new Error('The SmartArt layouts could not be loaded.');
}

/** Whether the library is here. Unlike {@link smartArtBuiltinLayouts} it starts no load. */
export const smartArtBuiltinLayoutsLoaded = (): boolean => loaded !== undefined;

/** The library when it has finished loading, else `undefined` (and a load is started). */
export function smartArtBuiltinLayouts(): BuiltinLayouts | undefined {
	if (!loaded) {
		void preloadSmartArtBuiltinLayouts();
	}
	return loaded;
}

/** The data fields a built-in layout swap changes, as a patch (see `smartArtLayoutSwitchPatch`). */
export function builtinLayoutPatch(
	data: PptxSmartArtData,
	layoutId: string,
): Partial<PptxSmartArtData> | undefined {
	const library = smartArtBuiltinLayouts();
	if (!library?.findBuiltinSmartArtLayout(layoutId)) {
		return undefined;
	}
	const next = library.applyBuiltinSmartArtLayout(data, layoutId);
	return {
		layoutType: next.layoutType,
		resolvedLayoutType: next.resolvedLayoutType,
		layout: next.layout,
		layoutDefinition: next.layoutDefinition,
		builtinLayoutId: next.builtinLayoutId,
		presLayoutVars: next.presLayoutVars,
		layoutDirty: next.layoutDirty,
		drawingDirty: next.drawingDirty,
		// Also for a new diagram, which has no shapes yet: left without any it would be drawn by the
		// approximation of the live renderer, not by the engine that writes the file.
		drawingShapes: [],
	};
}
