/**
 * The SmartArt style / colour-scheme patch every binding's inspector and the
 * SmartArt Design galleries share: merge the change into `smartArtData`, then
 * rebuild drawing shapes a structural edit had cleared (exactly what React's
 * `SmartArtPropertiesPanel.applySmartArtData` does with the element's box).
 *
 * Also the gallery catalogues with their pptx dictionary keys: the core model
 * offers five colour schemes and three style intensities, named after the
 * PowerPoint gallery entries they write; the catalogue itself is
 * product-neutral (`DIAGRAM_COLOR_ENTRIES` / `DIAGRAM_STYLE_ENTRIES` in
 * `ooxml-core/diagram`).
 *
 * @module render/ribbon-galleries/smartart-gallery-patch
 */
import { DIAGRAM_COLOR_ENTRIES, DIAGRAM_STYLE_ENTRIES } from 'ooxml-core/diagram';
import type { DiagramColorEntry } from 'ooxml-core/diagram';
import { SWITCHABLE_LAYOUT_TYPES, switchSmartArtLayout } from 'ooxml-core/pptx';
import type {
	PptxElement,
	SmartArtLayoutType,
	PptxSmartArtData,
	SmartArtColorScheme,
	SmartArtStyle,
} from 'ooxml-core/pptx';

import { builtinLayoutPatch, smartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import { resolvePalette } from '../smartart-drawing';
import { rebuildDrawingShapesIfCleared } from '../smartart-reflow-to-shapes';

/** `data` with `patch` merged, drawing shapes rebuilt when a structural edit cleared them. */
export function applySmartArtDataPatch(
	data: PptxSmartArtData,
	patch: Partial<PptxSmartArtData>,
	box?: { width: number; height: number },
	elementId = 'inspector',
): PptxSmartArtData {
	const next = { ...data, ...patch };
	// A model colour or style change without a built-in definition replaces an earlier pick.
	if (
		(patch.colorScheme !== undefined || patch.colorTransform !== undefined) &&
		!('builtinColorsXml' in patch)
	)
		delete next.builtinColorsXml;
	if (patch.style !== undefined && !('builtinQuickStyleXml' in patch))
		delete next.builtinQuickStyleXml;
	if (patch.style !== undefined) {
		next.quickStyleDirty = true;
		next.quickStyle = {
			...next.quickStyle,
			effectIntensity: patch.style === 'flat' ? 'subtle' : patch.style,
		};
	}
	return box
		? rebuildDrawingShapesIfCleared(
				next,
				next.layout,
				resolvePalette(next),
				next.style ?? 'flat',
				elementId,
				box,
			)
		: next;
}

type ThemeColors = Readonly<Record<string, string>>;

/**
 * The light colour of the deck's `theme` for a diagram that has none: one of the file gets it on
 * load, one made here has no theme of its own yet. Its panels are drawn from it.
 */
function lightColorPatch(data: PptxSmartArtData, theme?: ThemeColors): Partial<PptxSmartArtData> {
	const light = data.themeLightColor ?? theme?.lt1;
	return light ? { themeLightColor: light } : {};
}

/**
 * The fields a layout switch changes, for a binding that sends a patch rather
 * than the whole data. A switch also CLEARS the previous layout's parsed
 * `layoutDefinition` and `presLayoutVars`; a patch that leaves them out keeps
 * them on the element, and the layout engine then runs the old definition ahead
 * of the new family (the diagram keeps its old arrangement or breaks).
 * `drawingShapes` is forwarded cleared so the shapes are rebuilt. `theme` is the deck's colours.
 */
export function smartArtLayoutSwitchPatch(
	data: PptxSmartArtData,
	layout: SmartArtLayoutType,
	theme?: ThemeColors,
): Partial<PptxSmartArtData> {
	const light = lightColorPatch(data, theme);
	const updated = switchSmartArtLayout(data, layout);
	// A bare category used to leave no layout definition, so a coarse family renderer drew the
	// diagram. Apply the family's own built-in layout so the real DiagramML engine lays it out.
	const defaultId = smartArtBuiltinLayouts()?.defaultBuiltinSmartArtLayoutId(layout);
	const builtin = defaultId ? builtinLayoutPatch(data, defaultId) : undefined;
	if (builtin) {
		return { ...builtin, ...light, resolvedLayoutType: layout, layoutType: layout };
	}
	return {
		...light,
		layoutType: updated.layoutType,
		resolvedLayoutType: updated.resolvedLayoutType,
		layout: updated.layout,
		layoutDefinition: updated.layoutDefinition,
		builtinLayoutId: updated.builtinLayoutId,
		presLayoutVars: updated.presLayoutVars,
		layoutDirty: updated.layoutDirty,
		drawingDirty: updated.drawingDirty,
		drawingShapes: updated.drawingShapes,
	};
}

/**
 * `data` switched to layout `layout`: {@link smartArtLayoutSwitchPatch} merged onto it. For a
 * binding that applies whole data rather than a patch; every binding's layout switcher uses it so
 * all of them lay the diagram out with the family's built-in layout.
 */
export function switchSmartArtLayoutData(
	data: PptxSmartArtData,
	layout: SmartArtLayoutType,
	theme?: ThemeColors,
): PptxSmartArtData {
	if ((data.resolvedLayoutType ?? 'list') === layout) {
		return data;
	}
	return { ...data, ...smartArtLayoutSwitchPatch(data, layout, theme) };
}

/**
 * The element patch for a SmartArt style / colour change, or null for a non-SmartArt. `theme` is
 * the deck's colours.
 */
export function smartArtElementPatch(
	element: PptxElement | null,
	patch: Partial<PptxSmartArtData>,
	theme?: ThemeColors,
): { elementId: string; patch: Partial<PptxElement> } | null {
	if (element?.type !== 'smartArt' || !element.smartArtData) {
		return null;
	}
	const smartArtData = applySmartArtDataPatch(
		element.smartArtData,
		{ ...patch, ...lightColorPatch(element.smartArtData, theme) },
		{ width: element.width, height: element.height },
		element.id,
	);
	return { elementId: element.id, patch: { smartArtData } as Partial<PptxElement> };
}

const layoutFamily = (layout: string) => SWITCHABLE_LAYOUT_TYPES.find((type) => type === layout);

/** Whether picking `layout` changes nothing: the diagram is of that layout family already. */
export function isCurrentSmartArtLayout(
	data: PptxSmartArtData | undefined,
	layout: string,
): boolean {
	return layoutFamily(layout) !== undefined && (data?.resolvedLayoutType ?? 'list') === layout;
}

/**
 * The element patch that gives a diagram `layout`, a layout family or the id of a built-in layout;
 * null when that changes nothing. Needs the layout library: without it a family gets a simplified
 * layout and a built-in one nothing, so commands go through `createSmartArtLayoutSwitch`.
 */
export function smartArtLayoutElementPatch(
	element: PptxElement,
	layout: string,
	theme?: ThemeColors,
): { elementId: string; patch: Partial<PptxElement> } | null {
	if (element.type !== 'smartArt' || !element.smartArtData) {
		return null;
	}
	const data = element.smartArtData;
	if (isCurrentSmartArtLayout(data, layout)) {
		return null;
	}
	const family = layoutFamily(layout);
	// drawingShapes is forwarded (cleared) so the reflow regenerates the new layout.
	const patch = family
		? smartArtLayoutSwitchPatch(data, family)
		: smartArtBuiltinLayoutPatch(data, layout);
	return patch ? smartArtElementPatch(element, patch, theme) : null;
}

export interface SmartArtColorEntry {
	id: SmartArtColorScheme;
	section: 'colorful' | 'accent1' | 'accent2';
	/** PowerPoint's gallery name. */
	name: string;
	labelKey: string;
	/** Theme accents the scheme fills nodes with, in cycle order. */
	accents: DiagramColorEntry['accents'];
}

/** Dictionary keys of the colour schemes; the two ranges and two fills share a parameterised key. */
const COLOR_LABEL_KEYS: Readonly<Record<SmartArtColorScheme, string>> = {
	colorful1: 'pptx.gallery.smartArtColors.colorful1',
	colorful2: 'pptx.gallery.smartArtColors.colorfulRange',
	colorful3: 'pptx.gallery.smartArtColors.colorfulRange',
	monochromatic1: 'pptx.gallery.smartArtColors.coloredFill',
	monochromatic2: 'pptx.gallery.smartArtColors.coloredFill',
};

/** The product-neutral catalogue (`ooxml-core/diagram`) with the pptx dictionary keys. */
export const SMARTART_COLOR_ENTRIES: readonly SmartArtColorEntry[] = DIAGRAM_COLOR_ENTRIES.map(
	(entry) => ({ ...entry, labelKey: COLOR_LABEL_KEYS[entry.id] }),
);

export interface SmartArtStyleEntry {
	id: SmartArtStyle;
	name: string;
	labelKey: string;
}

const STYLE_LABEL_KEYS: Readonly<Record<SmartArtStyle, string>> = {
	flat: 'pptx.gallery.smartArtStyles.simpleFill',
	moderate: 'pptx.gallery.smartArtStyles.moderateEffect',
	intense: 'pptx.gallery.smartArtStyles.intenseEffect',
};

export const SMARTART_STYLE_ENTRIES: readonly SmartArtStyleEntry[] = DIAGRAM_STYLE_ENTRIES.map(
	(entry) => ({ ...entry, labelKey: STYLE_LABEL_KEYS[entry.id] }),
);

/** The patch that applies built-in layout `layoutId`, or `undefined` while the library loads. */
export function smartArtBuiltinLayoutPatch(
	data: PptxSmartArtData,
	layoutId: string,
): Partial<PptxSmartArtData> | undefined {
	return builtinLayoutPatch(data, layoutId);
}
