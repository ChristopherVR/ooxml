import { prepareSvgText } from '../../pdf/write';
import type { PdfSlideScene } from 'ooxml-core/pdf/write';
import { directions, loadDirections } from './directions';

/**
 * `scene` with its Hebrew, Arabic and other right-to-left text in the order it is drawn: the text of
 * its drawings, and the invisible text over what a host captured as a picture.
 */
export async function withDirectedText(scene: PdfSlideScene): Promise<PdfSlideScene> {
	for (const item of scene.items) {
		if (item.kind === 'svg') await prepareSvgText(item.svg, scene.fonts);
		else if (item.kind === 'text') await loadDirections(item.text);
	}
	const directed = directions();
	if (!directed) return scene;
	return {
		...scene,
		items: scene.items.map((item) =>
			item.kind === 'text' ? { ...item, text: directed.visualPdfText(item.text) } : item,
		),
	};
}
