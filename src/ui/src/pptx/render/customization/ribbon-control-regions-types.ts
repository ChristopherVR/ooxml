/**
 * Host UI in the place of one ribbon control (`customization.ribbon.controls`).
 *
 * @module render/customization/ribbon-control-regions-types
 */
import type { HostRegionRenderer } from 'ooxml-core/embedding';

import type { ViewerRegionContext } from './customization-regions';
import type { RibbonControlId } from './ribbon-control-ids';

/** What the renderer of a replaced ribbon control receives. */
export interface RibbonControlRegionContext extends Omit<ViewerRegionContext, 'region' | 'close'> {
	readonly region: `ribbon.${RibbonControlId}`;
	/** The built-in control is disabled (nothing suitable is selected, a read-only deck). */
	readonly disabled: boolean;
	/** The built-in control is on, such as Bold inside bold text. */
	readonly pressed: boolean;
	/**
	 * Do what the built-in button does. False, and nothing happens, when it is disabled or is not a
	 * plain button: a control that opens a menu or a gallery has no single command to run.
	 */
	readonly run: () => boolean;
}

/** A mount function, a custom element tag, or `{ element, properties }`. */
export type RibbonControlRenderer = HostRegionRenderer<HTMLElement, RibbonControlRegionContext>;

/** Replaced ribbon controls by catalogue id. */
export type RibbonControlRenderers = Partial<Record<RibbonControlId, RibbonControlRenderer>>;

/** The part of the context the viewer supplies. */
export type RibbonControlRegionBase = Omit<ViewerRegionContext, 'region' | 'close'>;

/** Marks a built-in control the host replaced; the ribbon stylesheet hides it. */
export const RIBBON_CONTROL_REPLACED_ATTR = 'data-pptx-control-replaced';
