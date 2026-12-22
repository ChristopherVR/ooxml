// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The approximate layout of a Word SmartArt that has no drawing (inserted or edited here, or saved
// without a cache), through the shared SmartArt layout engine (`diagram/layout-preview.ts`, which
// Excel uses too). Loaded only when such a diagram is shown (`diagram-paint.ts`, the editor's view).
import { previewDiagramLayout } from '../diagram/layout-preview';
import type { DocxDiagram } from './diagram';
import { diagramSchemeColors } from './diagram-theme';
import type { ThemeCatalog } from './theme-model';

/** The approximate layout of `diagram`'s nodes in its frame, with the document theme. */
export function previewDocxDiagram(diagram: DocxDiagram, theme?: ThemeCatalog) {
	return previewDiagramLayout({
		extentEmu: diagram.extentEmu,
		nodes: diagram.nodes,
		layoutId: diagram.layout?.uniqueId,
		family: diagram.layout?.family,
		colorsId: diagram.colorsId,
		source: diagram.layoutSource,
		scheme: diagramSchemeColors(theme),
		minorFont: theme?.fonts.minor.latin,
		formatScheme: theme?.formatScheme,
		connectorLines: true,
	});
}
