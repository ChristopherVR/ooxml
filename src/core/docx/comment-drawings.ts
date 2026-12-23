// Draws the charts, SmartArt and shapes in comments as pictures for the comments pane, each as SVG
// text the pane shows in an image element. Loaded only for a file whose comments hold one.
import type JSZip from 'jszip';
import type { CommentPicture } from './comment-content-model';
import { MAX_COMMENT_SVG } from './comment-content-model';
import { docxChartPaint } from './chart-paint';
import { chartsIn } from './chart-model';
import { diagramsIn } from './diagram-document';
import { docxDiagramShape, loadDocxDiagramPreview } from './diagram-paint';
import type { Block, InlineImage } from './model';
import { drawingShapeSvg, shapeSvg } from './shape-svg';
import type { ThemeCatalog } from './theme-model';

/** The most objects drawn in the comments of one file, and the most SVG text of them all. */
const MAX_OBJECTS = 200;
const MAX_SVG_TEXT = 8 * MAX_COMMENT_SVG;
const MAX_NAME = 500;

/** An object of a comment as it was read, and what the pane shows for it. */
export interface CommentObject {
	image: InlineImage;
	picture: CommentPicture;
}

function paint(
	{ chart, diagram, shape, widthPx, heightPx, altText, ...image }: InlineImage,
	theme: ThemeCatalog | undefined,
	idPrefix: string,
): { svg?: string | undefined; name?: string | undefined } {
	if (chart) {
		const drawn = docxChartPaint(chart, widthPx, heightPx, theme, altText);
		return { svg: drawn.svg, name: drawn.name ?? drawn.label };
	}
	if (diagram) {
		const group = docxDiagramShape(diagram, theme);
		return {
			svg: group && shapeSvg(group, widthPx, heightPx, theme, idPrefix),
			name: diagram.nodes.flatMap(({ text }) => text || []).join(', ') || 'SmartArt',
		};
	}
	return {
		svg: drawingShapeSvg(
			{
				...(shape && { shape }),
				...(image.textBoxContent && { textBoxContent: image.textBoxContent }),
				widthPx,
				heightPx,
			},
			theme,
			idPrefix,
		),
		name: image.title ?? image.drawingName,
	};
}

/** Reads the parts of `objects` and gives their pictures a drawing and a name. Never throws. */
export async function drawCommentObjects(
	objects: readonly CommentObject[],
	theme: ThemeCatalog | undefined,
	zip: JSZip,
): Promise<void> {
	const drawn = objects.slice(0, MAX_OBJECTS);
	const blocks: Block[] = [
		{ type: 'paragraph', id: 'comment', runs: drawn.map(({ image }) => ({ text: '', image })) },
	];
	const text = async (part: string) => zip.file(part)?.async('string');
	try {
		if (chartsIn(blocks).length) {
			const { resolveDocumentCharts } = await import('./chart');
			await resolveDocumentCharts(blocks, text, async (part) =>
				zip.file(part)?.async('uint8array'),
			);
		}
		if (diagramsIn(blocks).length) {
			const { resolveDocumentDiagrams } = await import('./diagram-resolve');
			await resolveDocumentDiagrams(blocks, text);
			await loadDocxDiagramPreview();
		}
	} catch {
		// What could be read is drawn; the rest keeps its name.
	}
	let left = MAX_SVG_TEXT;
	for (const [index, { image, picture }] of drawn.entries()) {
		try {
			const { svg, name } = paint(image, theme, `comment-${index}`);
			if (name && !picture.altText) picture.altText = name.slice(0, MAX_NAME);
			if (!svg || svg.length > Math.min(left, MAX_COMMENT_SVG)) continue;
			picture.svg = svg;
			left -= svg.length;
		} catch {
			// A drawing nothing can be made of is named.
		}
	}
}
