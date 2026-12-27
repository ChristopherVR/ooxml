import { getVisioPageLayers } from 'ooxml-core/visio';
import { editErrorMessage, loadModule } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller';
import type { LayerPropertiesDialog } from './layer-properties-dialog';
import type { RibbonCommand } from './ribbon-parts';

export const LAYER_PROPERTIES = 'Layer Properties';
/** The page shown and its background pages, with their layers. */
export function layerSources(state: ViewerState) {
	const model = state.document;
	const page = model?.pages[state.pageIndex];
	return model && page ? getVisioPageLayers(model, page.id) : [];
}

/** The Layer Properties command. Its dialog loads when first opened. */
export class ViewerLayerProperties {
	#dialog: LayerPropertiesDialog | undefined;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
	) {}
	async open(): Promise<void> {
		if (!this.#dialog) {
			const generation = this.controller.documentGeneration;
			try {
				const { LayerPropertiesDialog: Dialog } = await loadModule(
					() => import('./layer-properties-dialog'),
				);
				// Another drawing can have been opened, or the dialog, while it was loading.
				if (this.controller.destroyed || this.controller.documentGeneration !== generation) return;
				this.#dialog ??= new Dialog(this.root, this.controller, this.announce);
			} catch (error) {
				this.announce(editErrorMessage(error));
				return;
			}
		}
		this.#dialog.open();
	}
	render(state: ViewerState): void {
		const none = !layerSources(state).some((source) => source.layers?.length);
		const command = this.root.querySelector<RibbonCommand>('[command="layer-properties"]');
		if (command) {
			command.disabled = none;
			command.title = none
				? `${LAYER_PROPERTIES}: this page has no layers.`
				: `${LAYER_PROPERTIES}...`;
		}
		this.#dialog?.render(state);
	}
}
