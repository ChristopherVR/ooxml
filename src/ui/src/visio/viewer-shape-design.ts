import type { VisioShape } from 'ooxml-core/visio';
import { editErrorMessage, loadModule, visioSelectionIsOnPage } from 'ooxml-core/visio/ui';
import { canEditDiagram, type ViewerController, type ViewerState } from './controller';
import type { VisioShapeDesignKind } from './ribbon-action';
import type { RibbonCommand } from './ribbon-parts';
import type { ShapeDesignDialogs } from './shape-design-dialogs';
import { selectedShape } from './shape-inspector';
import type { ShapeOperations } from './shape-operations';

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

/** Developer > Shape Name, Behavior, Protection, Protect Document and Operations. The code and their wording load when first opened. */
export class ViewerShapeDesign {
	#dialogs: ShapeDesignDialogs | undefined;
	#operations: ShapeOperations | undefined;
	#closed = 0;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
	) {}
	async show(kind: VisioShapeDesignKind): Promise<void> {
		if (!this.#available(this.controller.state, kind)) return;
		const closed = this.#closed;
		let start: () => void;
		try {
			if (kind === 'name' || kind === 'protection' || kind === 'document') {
				const { ShapeDesignDialogs: Dialogs } = await loadModule(
					() => import('./shape-design-dialogs'),
				);
				start = () =>
					(this.#dialogs ??= new Dialogs(this.root, this.controller, this.announce)).open(kind);
			} else {
				const { ShapeOperations: Operations } = await loadModule(
					() => import('./shape-operations'),
				);
				start = () =>
					void (this.#operations ??= new Operations(
						this.root,
						this.controller,
						this.announce,
					)).start(kind);
			}
		} catch (error) {
			this.announce(editErrorMessage(error));
			return;
		}
		if (closed !== this.#closed || this.controller.destroyed) return;
		// The selection can have changed while the dialogs were loading.
		if (!this.#available(this.controller.state, kind)) return;
		start();
	}
	#available(state: ViewerState, kind: VisioShapeDesignKind): boolean {
		if (!canEditDiagram(state) || state.loading || state.edit.busy) return false;
		if (kind === 'document') return true;
		const count = shapeDesignTargets(state).length;
		return kind === 'name' || kind === 'behavior' ? count === 1 : count > 0;
	}
	render(state: ViewerState): void {
		this.#dialogs?.render(state);
		this.#operations?.render(state);
		for (const [id, kind] of [
			['shape-name', 'name'],
			['shape-behavior', 'behavior'],
			['shape-operations', 'union'],
			['shape-protection', 'protection'],
			['document-protection', 'document'],
		] as const) {
			const button = this.root.querySelector<RibbonCommand>(
				`[command="${id}"], [data-menu="${id}"]`,
			);
			if (button) button.disabled = !this.#available(state, kind);
		}
	}
	dispose(): void {
		this.#closed++;
		this.#dialogs?.dispose();
		this.#dialogs = undefined;
		this.#operations?.dispose();
		this.#operations = undefined;
	}
}
