// An approximate drawing for a Word SmartArt that has no cached drawing, through the shared
// SmartArt layout engine (`diagram/layout-preview.ts`, which Excel uses too). The editing UI
// carries that engine, so it registers it for Print Layout and the PDF export too
// (`diagram-paint.ts`), which then draw the same layout.
import type { DiagramDrawing } from '../../diagram/types';
import type { DocxDiagram } from '../diagram';
import { registerDocxDiagramPreview } from '../diagram-paint';
import * as preview from '../diagram-preview';

const { previewDocxDiagram } = preview;
export { previewDocxDiagram };

registerDocxDiagramPreview(() => Promise.resolve(preview));

/** The approximate drawing, in EMU relative to the diagram frame; undefined without nodes. */
export function approximateDiagramDrawing(diagram: DocxDiagram): DiagramDrawing | undefined {
	return previewDocxDiagram(diagram).drawing;
}
