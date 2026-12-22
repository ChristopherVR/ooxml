import { editErrorMessage, loadModule } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller';
import type { VisioShapeSheetKind } from './ribbon-action';
import type { RibbonCommand } from './ribbon-parts';
import type { ShapeSheetWindow } from './shape-sheet-window';

type Run = (action: () => Promise<void>, success: string) => void;

/** Developer > Show ShapeSheet. The window and its wording load when it is first asked for. */
export class ViewerShapeSheet {
	#window: ShapeSheetWindow | undefined;
	/** Counts closings: a window still loading then does not open (the viewer may be shown again). */
	#closed = 0;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
		private readonly run: Run,
	) {}
	async show(kind: VisioShapeSheetKind): Promise<void> {
		const { document, pageIndex, selectedShape } = this.controller.state;
		const page = document?.pages[pageIndex];
		if (!page) return;
		if (kind === 'shape' && !selectedShape) {
			this.announce('Select a shape to show its ShapeSheet.');
			return;
		}
		const closed = this.#closed;
		let Window: typeof ShapeSheetWindow;
		try {
			({ ShapeSheetWindow: Window } = await loadModule(
				() => import('./shape-sheet-window'),
				'ShapeSheetWindow',
			));
		} catch (error) {
			this.announce(editErrorMessage(error));
			return;
		}
		if (closed !== this.#closed || this.controller.destroyed) return;
		this.#window ??= new Window(this.root, this.controller, this.run);
		await this.#window.open(
			kind === 'document'
				? { document: true }
				: kind === 'page'
					? { pageId: page.id }
					: { pageId: page.id, shapeId: selectedShape!.id },
		);
	}
	render(state: ViewerState): void {
		this.#window?.render(state);
		const menu = this.root.querySelector<RibbonCommand>('[data-menu="shape-sheet"]');
		if (!menu) return;
		// A legacy .vsd or .vdx drawing keeps no ShapeSheet parts that this window can read.
		const readable = !!state.document && !state.loading && state.edit.sourceAvailable;
		menu.disabled = !readable;
		menu.toggleAttribute('main-disabled', readable && !state.selectedShape);
		const shape = menu.querySelector<RibbonCommand>('[command="shape-sheet-shape"]');
		if (shape) shape.disabled = !state.selectedShape;
	}
	dispose(): void {
		this.#closed++;
		this.#window?.dispose();
		this.#window = undefined;
	}
}
