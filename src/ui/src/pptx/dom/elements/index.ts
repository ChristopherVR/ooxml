import { createElementRendererRegistry } from '../registry';
import type { ElementRendererRegistry } from '../types';
import { renderLazyChartElement } from '../chart-engine';
import { renderConnectorElement } from './connector';
import { renderGroupElement } from './group';
import { renderImageElement } from './image';
import { renderPlaceholderElement } from './placeholder';
import { renderTableElement } from './table';
import { registerExtraRenderers } from './register-extras';
import { registerRichMediaRenderers } from './register-rich-media';
import { registerTableChartRenderers } from './register-table-chart';
import { renderTextShapeElement } from './text-shape';

export { renderChartElement, renderChartSvgElement } from './chart';
export { renderConnectorElement } from './connector';
export { renderGroupElement } from './group';
export { renderImageElement } from './image';
export { renderInkElement } from './ink';
// Shared by `ink.ts`'s committed-stroke rendering and the Draw tool's live
// in-progress preview overlay (`editor/ink-live-preview-overlay.ts`), so both
// paint an `InkStrokeView` (plain path / pressure circles / tilt nib marks)
// identically.
export { buildStrokeSvg } from './ink-stroke-svg';
export { renderMediaElement } from './media';
export { renderOleElement } from './ole';
export { renderPlaceholderElement } from './placeholder';
export { registerRichMediaRenderers } from './register-rich-media';
export { registerExtraRenderers } from './register-extras';
export { registerTableChartRenderers } from './register-table-chart';
export { renderSmartArtElement, renderSmartArtSvg } from './smartart';
export { renderSmartArt3DElement } from './smartart-3d';
export { renderTableElement } from './table';
export { collectThreeViews, withReusableThreeViews } from './three-view-reuse';
export { renderTextBlock } from './text-block';
export { renderTextShapeElement } from './text-shape';

/** The built-in renderers but `table` and `chart`, and the typed placeholder fallback. */
function registerBuiltInRenderers(registry: ElementRendererRegistry): ElementRendererRegistry {
	registry.register('text', renderTextShapeElement);
	registry.register('shape', renderTextShapeElement);
	registry.register('image', renderImageElement);
	registry.register('picture', renderImageElement);
	registry.register('group', renderGroupElement);
	registry.register('connector', renderConnectorElement);
	registerRichMediaRenderers(registry);
	registerExtraRenderers(registry);
	registry.setFallback(renderPlaceholderElement);
	return registry;
}

/**
 * The registry the viewer uses by default.
 *
 * Dedicated renderers: `text`, `shape`, `image`, `picture`, `group`,
 * `connector`, `table`, `chart`, `smartArt`, `media`, `ink`, `ole`,
 * `contentPart`, `zoom`, and `model3d`. Only unknown extension elements fall
 * through to the typed placeholder fallback.
 */
export function createDefaultRegistry(): ElementRendererRegistry {
	const registry = registerBuiltInRenderers(createElementRendererRegistry());
	registerTableChartRenderers(registry);
	return registry;
}

/**
 * {@link createDefaultRegistry} with the chart engine loaded on demand
 * (`renderLazyChartElement`, `../chart-engine.ts`): a page that draws no chart never downloads
 * it. The host prepares the engine before it draws a deck with charts and repaints when it
 * arrives (`loadPptxChartEngine`, `onPptxChartEngine`), as the vanilla viewer does.
 */
export function createLazyChartRegistry(): ElementRendererRegistry {
	const registry = registerBuiltInRenderers(createElementRendererRegistry());
	registry.register('table', renderTableElement);
	registry.register('chart', renderLazyChartElement);
	return registry;
}
