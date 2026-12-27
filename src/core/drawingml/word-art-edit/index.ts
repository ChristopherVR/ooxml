// What an editor of WordArt needs beside reading and drawing it: the draggable adjustments of a
// transform, and a gradient's stops with their theme colours. Its own entry
// (`ooxml-core/drawingml/word-art-edit`), loaded with the first handle or WordArt dialog.
export * from './adjustment-handles';
export { mixHex } from '../picture-adjust-catalog';
export { readWarpAdjustments } from '../warp-adjustments';
export {
	MAX_WORD_ART_GRADIENT_STOPS,
	wordArtGradientCss,
	wordArtGradientFrom,
	wordArtGradientPaint,
	wordArtGradientRadii,
	wordArtOpacity,
	wordArtGradientStops,
	wordArtSolidFill,
	wordArtSrgb,
	type GradientPaintSource,
	type WordArtGradientPaint,
	type WordArtGradientPath,
} from '../word-art-gradient';
export { resolveWordArtTheme, wordArtColors } from '../word-art-theme';
