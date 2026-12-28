import { canEditDiagram } from './controller';
import type { VisioEdit, VisioShape } from 'ooxml-core/visio';
import { editErrorMessage, loadModule } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller';
import type { VisioPictureAction } from './ribbon-action';
import type { RibbonCommand } from './ribbon-parts';
import type { PictureDialog } from './picture-dialog';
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
	if (!page || state.selectedShapes.length !== 1 || !(shape?.image || shape?.foreignVector))
		return undefined;
	return { pageId: page.id, shapeId: shape.id };
}

/**
 * Picture Format > Adjust and Crop: one core edit per command, on the
 * selected picture. Core admission decides whether the picture can take it.
 */
export class ViewerPictureFormat {
	#dialog: PictureDialog | undefined;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly edit: (run: () => Promise<void>, message: string) => void,
		private readonly announce: (message: string) => void = () => {},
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
	private shape(state: ViewerState): VisioShape | undefined {
		return selectedShape(state.document, state.selectedShape, state.pageIndex);
	}
	/** Visio draws a metafile the same whatever its picture cells say. */
	private bitmapReason(state: ViewerState): string | undefined {
		const shape = this.shape(state);
		return shape?.foreignVector || shape?.image?.sourceMimeType === 'image/x-emf'
			? 'Picture adjustments do not change a metafile picture.'
			: undefined;
	}
	private async openDialog(): Promise<void> {
		const generation = this.controller.documentGeneration;
		try {
			const { PictureDialog: Dialog } = await loadModule(() => import('./picture-dialog'));
			// Another drawing or shape can have been chosen while the dialog was loading.
			const { state } = this.controller;
			const target = selectedPicture(state);
			const image = this.shape(state)?.image;
			if (this.controller.destroyed || this.controller.documentGeneration !== generation) return;
			if (!target || !image || (this.reason(state) ?? this.bitmapReason(state))) return;
			this.#dialog ??= new Dialog(this.root, (edit) =>
				this.edit(() => this.controller.applyEdits([edit]), 'Adjusted the picture.'),
			);
			this.#dialog.open(target, image);
		} catch (error) {
			this.announce(editErrorMessage(error));
		}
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
		if (action.type !== 'picture-crop' && this.bitmapReason(state)) return;
		if (action.type === 'picture-dialog') return void this.openDialog();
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
		this.#dialog?.render(selectedPicture(state));
		const reason = this.reason(state);
		const adjustReason = reason ?? this.bitmapReason(state);
		const rasterReason = reason ?? this.rasterReason(state);
		for (const [selector, disabled] of [
			['[data-menu="picture-brightness"]', adjustReason],
			['[data-menu="picture-contrast"]', adjustReason],
			['[command="picture-dialog"]', adjustReason],
			['[data-menu="picture-crop"]', reason],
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
