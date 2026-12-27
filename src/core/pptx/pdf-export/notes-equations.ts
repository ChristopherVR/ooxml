import { drawSvgLayers, parseSvgMarkup } from '../../pdf/write';
import type { PdfFontSet, PdfVectorPage } from 'ooxml-core/pdf/write';
import { getOmmlMathFontSize } from '../../math/omml-color';
import type { SvgEquationDrawing } from '../converter/svg-text-runs';
import type { PptxSlide, TextSegment } from '../core/types';
import { loadDirections } from './directions';
import { POINTS_PER_PIXEL } from './page-layout';

/** The size in pixels an equation without a size of its own is drawn at, to be scaled. */
const DRAWN_SIZE = 100;
/** What the notes of one slide may hold; an equation past it is printed as its stand-in text. */
const MAX_EQUATIONS = 500;

interface PdfNotesEquation {
	drawing: SvgEquationDrawing;
	svg: Element;
	/** Its own runs name its size. */
	sized: boolean;
}

/** The drawn equations of a slide's notes, by the tree of each. */
export type PdfNotesEquations = ReadonlyMap<object, PdfNotesEquation>;

/**
 * Draws the equations in a slide's notes, for `paintPptxPdfNotes`, and loads what right-to-left
 * notes need.
 */
export async function readPptxPdfNotesEquations(
	slide: Pick<PptxSlide, 'notes' | 'notesSegments'>,
): Promise<PdfNotesEquations> {
	const segments = slide.notesSegments ?? [];
	await loadDirections(
		(slide.notes ?? '') + segments.map(({ text }) => text).join(''),
		segments.some(({ paragraphProperties, style }) => paragraphProperties?.rtl ?? style.rtl),
	);
	const equations = new Map<object, PdfNotesEquation>();
	const sources = new Set<NonNullable<TextSegment['equationXml']>>();
	for (const { equationXml } of segments)
		if (equationXml && sources.size < MAX_EQUATIONS) sources.add(equationXml);
	if (!sources.size) return equations;
	const { drawPptxEquation } = await import('../converter/static-equation');
	for (const source of sources) {
		const drawing = drawPptxEquation(source, DRAWN_SIZE);
		const svg = drawing && (await parseSvgMarkup(drawing.svg));
		if (svg)
			equations.set(source, { drawing, svg, sized: getOmmlMathFontSize(source) !== undefined });
	}
	return equations;
}

/** How large `source` is in a line of `size` points, in points. */
export function notesEquationDrawing(
	equations: PdfNotesEquations | undefined,
	source: object,
	size: number,
): SvgEquationDrawing | undefined {
	const equation = equations?.get(source);
	if (!equation) return undefined;
	const { drawing, sized } = equation;
	const scale = sized ? POINTS_PER_PIXEL : size / DRAWN_SIZE;
	return {
		...drawing,
		widthPx: drawing.widthPx * scale,
		heightPx: drawing.heightPx * scale,
		descentPx: drawing.descentPx * scale,
	};
}

/** Paints an equation {@link notesEquationDrawing} placed, with its left end and baseline at a point. */
export function paintNotesEquation(
	page: PdfVectorPage,
	{ drawing, svg }: PdfNotesEquation,
	placed: SvgEquationDrawing,
	at: { x: number; baseline: number },
	color: string,
	fonts: PdfFontSet,
): void {
	const scale = placed.widthPx / drawing.widthPx;
	svg.setAttribute('color', drawing.color ?? color);
	page.save();
	page.concat([scale, 0, 0, scale, at.x, at.baseline + placed.descentPx - placed.heightPx]);
	drawSvgLayers(page, svg, new Map(), fonts);
	page.restore();
}
