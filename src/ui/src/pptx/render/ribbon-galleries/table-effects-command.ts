/**
 * Table Design > Effects before its menu has loaded: the button. Opening it loads the menu
 * (`table-effects-gallery.ts`, in `on-demand.ts`), which this module hands over to from then on.
 *
 * @module render/ribbon-galleries/table-effects-command
 */
import { onDemand } from '../../on-demand-loader';
import type { RibbonGalleryModule } from './gallery-module';

const labelKey = 'pptx.gallery.tableDesign.effects';
const label = 'Effects';

export const TABLE_EFFECTS_COMMAND: RibbonGalleryModule = {
	build(ctx) {
		return (
			onDemand()?.TABLE_EFFECTS_GALLERY.build(ctx) ?? {
				id: 'tableEffects',
				labelKey,
				label,
				disabled: ctx.element?.type !== 'table',
				onDemand: () => TABLE_EFFECTS_COMMAND.build(ctx),
				// Never shown: a gallery without entries is disabled.
				sections: [
					{
						id: 'loading',
						columns: 1,
						tileWidth: 0,
						tileHeight: 0,
						items: [{ id: 'loading', labelKey, label, previewSvg: '', applied: false }],
					},
				],
			}
		);
	},
	apply: (itemId, ctx) => onDemand()?.TABLE_EFFECTS_GALLERY.apply(itemId, ctx) ?? null,
};
