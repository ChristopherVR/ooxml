import { canEditDiagram } from './controller';
import type { VisioEdit } from 'ooxml-core/visio';
import type { ViewerController, ViewerState } from './controller';
import type { VisioPictureAction } from './ribbon-action';
import type { RibbonCommand } from './ribbon-parts';
import { selectedShape } from './shape-inspector';

/** The formats Compress Pictures and Auto Balance read. */
const RASTERS: ReadonlySet<string> = new Set([
	'image/png',
	'image/jpeg',
	'image/gif',
	'image/tiff',
]);

/** The picture a single selection names, when it is a picture on the current page. */
export function selectedPicture(
	state: ViewerState,
): { pageId: string; shapeId: string } | undefined {
	const page = state.document?.pages[state.pageIndex];
	const shape = selectedShape(state.document, state.selectedShape, state.pageIndex);
	if (!page || state.selectedShapes.length !== 1 || !shape?.image) return undefined;
	return { pageId: page.id, shapeId: shape.id };
}

/**
 * Picture Format > Adjust and Crop: one core edit per command, on the
 * selected picture. Core admission decides whether the picture can take it.
 */
export class ViewerPictureFormat {
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly edit: (run: () => Promise<void>, message: string) => void,
	) {}
	reason(state: ViewerState): string | undefined {
		if (!canEditDiagram(state)) return 'Open a .vsdx file to edit a picture.';
		if (state.loading || state.edit.busy) return 'Wait for the current operation to finish.';
		if (!selectedPicture(state)) return 'Select one picture to adjust or crop it.';
		return undefined;
	}
	private rasterReason(state: ViewerState): string | undefined {
		const shape = selectedShape(state.document, state.selectedShape, state.pageIndex);
		const mime = shape?.image?.sourceMimeType ?? shape?.image?.mimeType;
		if (shape?.oleObject || !mime || !RASTERS.has(mime))
			return 'Select an embedded PNG, JPEG, GIF or TIFF picture.';
		return undefined;
	}
	/** Visio draws a metafile the same whatever its picture cells say, and we cannot crop one. */
	private bitmapReason(state: ViewerState, use: 'adjust' | 'crop'): string | undefined {
		const shape = selectedShape(state.document, state.selectedShape, state.pageIndex);
		if (shape?.image?.sourceMimeType !== 'image/x-emf') return undefined;
		return use === 'crop'
			? 'A metafile picture cannot be cropped here.'
			: 'Brightness and contrast do not change a metafile picture.';
	}
	run(action: VisioPictureAction): void {
		const state = this.controller.state;
		const target = selectedPicture(state);
		if (!target || this.reason(state) !== undefined) return;
		if (action.type === 'picture-auto-balance' || action.type === 'picture-compression') {
			if (this.rasterReason(state)) return;
			const compress = action.type === 'picture-compression';
			const edit: VisioEdit = compress
				? { type: 'compress-picture', ...target, targetPpi: action.targetPpi }
				: { type: 'auto-balance-picture', ...target };
			this.edit(
				() => this.controller.applyEdits([edit]),
				compress ? 'Compressed the picture.' : 'Adjusted the picture.',
			);
			return;
		}
		if (this.bitmapReason(state, action.type === 'picture-crop' ? 'crop' : 'adjust')) return;
		const edit: VisioEdit =
			action.type === 'picture-crop'
				? { type: 'crop-picture', ...target, crop: action.crop }
				: {
						type: 'set-picture-adjust',
						...target,
						...(action.brightness === undefined ? {} : { brightness: action.brightness }),
						...(action.contrast === undefined ? {} : { contrast: action.contrast }),
					};
		const message =
			action.type === 'picture-crop'
				? action.crop === 'square'
					? 'Cropped the picture to a square.'
					: 'Reset the picture crop.'
				: 'Adjusted the picture.';
		this.edit(() => this.controller.applyEdits([edit]), message);
	}
	render(state: ViewerState): void {
		const reason = this.reason(state);
		const adjustReason = reason ?? this.bitmapReason(state, 'adjust');
		const rasterReason = reason ?? this.rasterReason(state);
		for (const [selector, disabled] of [
			['[data-menu="picture-brightness"]', adjustReason],
			['[data-menu="picture-contrast"]', adjustReason],
			['[data-menu="picture-crop"]', reason ?? this.bitmapReason(state, 'crop')],
			['[data-menu="picture-compression"]', rasterReason],
			['[command="picture-auto-balance"]', rasterReason],
		] as const) {
			const menu = this.root.querySelector<RibbonCommand>(selector);
			if (!menu) continue;
			menu.disabled = disabled !== undefined;
			menu.toggleAttribute('disabled', disabled !== undefined);
			menu.title = disabled
				? `${menu.getAttribute('label') ?? ''}: ${disabled}`
				: (menu.getAttribute('label') ?? '');
		}
	}
}
