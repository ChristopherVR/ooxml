/**
 * Thin re-export shim → vendored `pptx-viewer-shared`
 * (`render/inspector-helpers`).
 *
 * The pure inspector-panel value readers + shapeStyle/textStyle patch builders
 * were extracted to shared and are consumed by every binding. This shim
 * preserves the historical Angular import surface.
 */

export type { ShapeStyleChanges, TextStyleChanges } from 'ooxml-ui/pptx';
export {
	fillColorOf,
	strokeColorOf,
	textColorAtHeldSelection,
	textColorOf,
	fontSizeOf,
	isBold,
	isItalic,
	isUnderline,
	shapeStylePatch,
	textFontSizePatch,
	textStylePatch,
} from 'ooxml-ui/pptx';
