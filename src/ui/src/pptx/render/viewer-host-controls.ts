/**
 * The parts of the imperative viewer handle that let a host drive the editor from its own
 * controls: the Draw tab's tool, colour and width, and the AI bridge.
 *
 * Every binding keeps this state in its own store, so the shared part is the contract: which
 * values are accepted, and that a viewer that may not edit refuses the same calls everywhere (see
 * `viewer-api-guard`).
 *
 * @module render/viewer-host-controls
 */
import { normalizePaletteHex } from 'ooxml-core/color';

import type { PptxAiBridge } from '../ai/bridge';
import type { PowerPointViewerAPI } from '../types';
import { DRAW_RIBBON_TOOLS } from './ribbon-draw-state';
import type { RibbonDrawTool } from './ribbon-draw-state';

/** The handle methods {@link createDrawingControls} builds. */
export type ViewerDrawingControls = Pick<
	PowerPointViewerAPI,
	'getActiveTool' | 'setActiveTool' | 'setDrawingColor' | 'setDrawingWidth'
>;

/** Where a binding keeps the Draw tab's state. Read on every call. */
export interface DrawingControlsPort {
	canEdit(): boolean;
	getTool(): RibbonDrawTool;
	setTool(tool: RibbonDrawTool): void;
	setColor(color: string): void;
	setWidth(width: number): void;
}

/**
 * The drawing methods of the handle over a binding's own state. A value the Draw tab could not
 * have produced is ignored (an unknown tool, a colour that is not a hex colour, a width that is
 * not a number), and so is picking a drawing tool while the viewer may not edit; `'select'` is
 * always accepted, so a host can put the pen down.
 */
export function createDrawingControls(port: DrawingControlsPort): ViewerDrawingControls {
	return {
		getActiveTool: () => port.getTool(),
		setActiveTool(tool) {
			const isKnown = DRAW_RIBBON_TOOLS.some(({ id }) => id === tool);
			if (isKnown && (tool === 'select' || port.canEdit())) {
				port.setTool(tool);
			}
		},
		setDrawingColor(color) {
			const hex = normalizePaletteHex(color);
			if (hex) {
				port.setColor(hex);
			}
		},
		setDrawingWidth(width) {
			if (Number.isFinite(width)) {
				port.setWidth(Math.max(1, Math.round(width)));
			}
		},
	};
}

/**
 * `bridge` for a host: the same object the built-in assistant uses, whose writes do nothing while
 * `canEdit()` is false. The assistant's own bridge turns editing on for a write the user approved;
 * a host asking through the handle has no such approval, so it is refused like `updateElement` is.
 */
export function gateHostAiBridge(bridge: PptxAiBridge, canEdit: () => boolean): PptxAiBridge {
	const host: PptxAiBridge = {
		...bridge,
		applySlidesUpdate(updater, label) {
			if (canEdit()) {
				bridge.applySlidesUpdate(updater, label);
			}
		},
		updateElement(slideIndex, elementId, updates) {
			if (canEdit()) {
				bridge.updateElement(slideIndex, elementId, updates);
			}
		},
		applyTheme(updates) {
			if (canEdit()) {
				bridge.applyTheme(updates);
			}
		},
	};
	if (bridge.applyDeckData) {
		host.applyDeckData = (updater, label) => {
			if (canEdit()) {
				bridge.applyDeckData?.(updater, label);
			}
		};
	}
	return host;
}
