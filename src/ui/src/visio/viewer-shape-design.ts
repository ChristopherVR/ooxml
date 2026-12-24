import type { VisioShape } from 'ooxml-core/visio';
import { editErrorMessage, loadModule, visioSelectionIsOnPage } from 'ooxml-core/visio/ui';
import { canEditDiagram, type ViewerController, type ViewerState } from './controller';
import type { VisioShapeDesignKind } from './ribbon-action';
import type { RibbonCommand } from './ribbon-parts';
import type { ShapeDesignDialogs } from './shape-design-dialogs';
import { selectedShape } from './shape-inspector';

/** The selected shapes a Shape Design edit can name; a part only its master has is not on the page. */
export function shapeDesignTargets(state: ViewerState): VisioShape[] {
	const page = state.document?.pages[state.pageIndex];
	if (!page) return [];
	const shapes = state.selectedShapes.map((shape) =>
		visioSelectionIsOnPage(shape, page.id) && /^\d+$/.test(shape.id)
			? selectedShape(state.document, shape, state.pageIndex)
			: undefined,
	);
	return shapes.some((shape) => !shape) ? [] : (shapes as VisioShape[]);
}

/** Developer > Shape Name, Protection and Protect Document. The dialogs and their wording load when first opened. */
export class ViewerShapeDesign {
	#dialogs: ShapeDesignDialogs | undefined;
	#closed = 0;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
	) {}
	async show(kind: VisioShapeDesignKind): Promise<void> {
		if (!this.#available(this.controller.state, kind)) return;
		const closed = this.#closed;
		let Dialogs: typeof ShapeDesignDialogs;
		try {
			({ ShapeDesignDialogs: Dialogs } = await loadModule(() => import('./shape-design-dialogs')));
		} catch (error) {
			this.announce(editErrorMessage(error));
			return;
		}
		if (closed !== this.#closed || this.controller.destroyed) return;
		// The selection can have changed while the dialogs were loading.
		if (!this.#available(this.controller.state, kind)) return;
		this.#dialogs ??= new Dialogs(this.root, this.controller, this.announce);
		this.#dialogs.open(kind);
	}
	#available(state: ViewerState, kind: VisioShapeDesignKind): boolean {
		if (!canEditDiagram(state) || state.loading || state.edit.busy) return false;
		if (kind === 'document') return true;
		const count = shapeDesignTargets(state).length;
		return kind === 'name' ? count === 1 : count > 0;
	}
	render(state: ViewerState): void {
		this.#dialogs?.render(state);
		for (const [id, kind] of [
			['shape-name', 'name'],
			['shape-protection', 'protection'],
			['document-protection', 'document'],
		] as const) {
			const button = this.root.querySelector<RibbonCommand>(`[command="${id}"]`);
			if (button) button.disabled = !this.#available(state, kind);
		}
	}
	dispose(): void {
		this.#closed++;
		this.#dialogs?.dispose();
		this.#dialogs = undefined;
	}
}
