import type { DocumentModel } from 'ooxml-core/docx';
import type { ResolvedPos } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import type { RulerBand } from '../chrome/ruler';
import { resolvedAttrs } from './paragraph-format';
import { resolvedNodeTabStops } from './resolved-tab-stops';
import {
	updateRuler,
	updateVerticalRuler,
	type RulerGeometry,
	type VerticalRulerGeometry,
} from './ruler';
import { tableStyleAt } from './styled-paragraphs';

const px = (twips: unknown) =>
	typeof twips === 'number' && Number.isFinite(twips) ? twips / 15 : 0;

/** The page the rulers lie over: its element, dimensions, margins and column gutters in CSS pixels at 100%. */
export interface RulerPage
	extends
		Pick<RulerGeometry, 'pageWidth' | 'marginLeft' | 'marginRight' | 'bands'>,
		Partial<VerticalRulerGeometry> {
	element: HTMLElement;
}

/** Finds the printed page of a paragraph; `section` is the caret's, when it is in the body. */
export type PrintedPageLookup = (
	blockId: string | undefined,
	offset: number,
	section?: number,
) => RulerPage | undefined;

/** The paragraph at the start of the selection, also when a table or a drawing is selected. */
function caretParagraph($from: ResolvedPos): { id?: string; offset: number } {
	if ($from.parent.isTextblock)
		return { id: String($from.parent.attrs.id), offset: $from.parentOffset };
	let id: string | undefined;
	$from.doc.nodesBetween($from.pos, $from.doc.content.size, (node) => {
		if (id === undefined && node.isTextblock) id = String(node.attrs.id);
		return id === undefined;
	});
	return { ...(id !== undefined && { id }), offset: 0 };
}

/** Table cell divider bands for the row enclosing `$from`, if the caret is inside a table. */
function tableCellBands($from: ResolvedPos, marginLeft: number, bodyWidth: number): RulerBand[] {
	for (let depth = $from.depth; depth > 0; depth--) {
		const row = $from.node(depth);
		if (row.type.name !== 'table_row' || row.childCount < 2) continue;
		const widths: number[] = [];
		let explicitTotal = 0;
		let missing = 0;
		for (let i = 0; i < row.childCount; i++) {
			const cell = row.child(i);
			const raw = cell.attrs.colwidth as number[] | null | undefined;
			const w =
				Array.isArray(raw) && raw.length
					? raw.reduce((sum, v) => sum + (Number.isFinite(v) && v > 0 ? v : 0), 0)
					: Number(cell.attrs.widthTwips) > 0
						? Number(cell.attrs.widthTwips) / 15
						: 0;
			widths.push(w);
			if (w > 0) explicitTotal += w;
			else missing += 1;
		}
		const fallback = missing > 0 ? Math.max(0, bodyWidth - explicitTotal) / missing : 0;
		const bands: RulerBand[] = [];
		let x = marginLeft;
		for (let i = 0; i < widths.length - 1; i++) {
			x += widths[i]! > 0 ? widths[i]! : fallback;
			bands.push({ start: Math.round(x) - 2, width: 4, kind: 'cell' });
		}
		return bands;
	}
	return [];
}

/**
 * The ruler geometry for the paragraph holding the selection, on `page` or else on the continuous
 * surface, whose one sheet has the document's page attributes.
 */
export function rulerGeometry(
	view: EditorView,
	model: DocumentModel,
	page?: Pick<RulerGeometry, 'pageWidth' | 'marginLeft' | 'marginRight' | 'bands'>,
): RulerGeometry {
	const {
		doc,
		selection: { $from },
	} = view.state;
	const { attrs } = doc;
	const paragraph = resolvedAttrs(
		$from.parent.attrs,
		model,
		tableStyleAt(doc, $from.pos, model)?.paragraph,
	);
	const hanging = px(paragraph.hangingTwips);
	const stops = resolvedNodeTabStops($from.parent.attrs, model).map((stop) => ({
		position: px(stop.posTwips),
		align: stop.align,
	}));
	const pageWidth = page?.pageWidth ?? (Number(attrs.pageWidth) || 816);
	const marginLeft = page?.marginLeft ?? (Number(attrs.marginLeft) || 0);
	const marginRight = page?.marginRight ?? (Number(attrs.marginRight) || 0);
	const bands = [
		...(page?.bands ?? []),
		...tableCellBands($from, marginLeft, Math.max(0, pageWidth - marginLeft - marginRight)),
	];
	return {
		pageWidth,
		marginLeft,
		marginRight,
		indentLeft: px(paragraph.indentStartTwips ?? paragraph.indentLeftTwips),
		indentRight: px(paragraph.indentEndTwips ?? paragraph.indentRightTwips),
		firstLine: hanging ? -hanging : px(paragraph.firstLineTwips),
		...(stops.length ? { tabStops: stops } : {}),
		...(bands.length ? { bands } : {}),
	};
}

/** The sheet of the continuous surface as it is drawn (Web Layout's is as wide as the canvas). */
function continuousPage(paper: HTMLElement): RulerPage | undefined {
	if (!paper.offsetWidth) return undefined;
	const style = getComputedStyle(paper);
	return {
		element: paper,
		pageWidth: paper.offsetWidth,
		marginLeft: parseFloat(style.paddingLeft) || 0,
		marginRight: parseFloat(style.paddingRight) || 0,
	};
}

/**
 * Moves the ruler over `page`. The canvas centres pages of different widths, sets them side by side
 * and scrolls sideways when one is wider than it, so the page's own box is the only place to read.
 * Both margins are set: with one of them the canvas's text direction would pick the side it counts
 * from. In the canvas's scrolled content, so scrolling moves the ruler with the page.
 */
function placeRuler(ruler: HTMLElement, page: HTMLElement, zoom: number): void {
	const canvas = ruler.parentElement;
	const box = page.getBoundingClientRect();
	if (!canvas || !box.width) return;
	const style = getComputedStyle(canvas);
	const start = parseFloat(style.paddingLeft) || 0;
	const width = canvas.clientWidth - start - (parseFloat(style.paddingRight) || 0);
	const left =
		box.left - canvas.getBoundingClientRect().left - canvas.clientLeft - start + canvas.scrollLeft;
	const margins = [left, width - left - box.width].map(
		(value) => `${Math.round((value / zoom) * 1000) / 1000}px`,
	);
	[ruler.style.marginLeft, ruler.style.marginRight] = margins as [string, string];
}

function placeVerticalRuler(ruler: HTMLElement, page: HTMLElement, zoom: number): void {
	const canvas = ruler.parentElement;
	const box = page.getBoundingClientRect();
	if (!canvas || !box.height) return;
	const top = box.top - canvas.getBoundingClientRect().top - canvas.clientTop + canvas.scrollTop;
	ruler.style.top = `${Math.round((top / zoom) * 1000) / 1000}px`;
}

/** The page each ruler lies over, kept while the layout is a moment behind the caret's paragraph. */
const pages = new WeakMap<HTMLElement, RulerPage>();

export interface RulerSource {
	ruler: HTMLElement;
	verticalRuler?: HTMLElement | undefined;
	paper: HTMLElement;
	view: EditorView;
	model: DocumentModel;
	/** Print Layout's pages, while they are on screen. */
	printed?: { pageOf: PrintedPageLookup; section?: number } | undefined;
}

/** Redraws the ruler(s) for the current selection, page and zoom. */
export function syncRuler({
	ruler,
	verticalRuler,
	paper,
	view,
	model,
	printed,
}: RulerSource): void {
	const { id, offset } = caretParagraph(view.state.selection.$from);
	const last = pages.get(ruler);
	const page = printed
		? (printed.pageOf(id, offset, printed.section) ??
			(last?.element !== paper && last?.element.isConnected ? last : undefined) ??
			printed.pageOf(undefined, 0))
		: continuousPage(paper);
	if (page) pages.set(ruler, page);
	const zoom = Number(paper.style.getPropertyValue('--dve-zoom')) || 1;
	updateRuler(ruler, rulerGeometry(view, model, page), zoom);
	placeRuler(ruler, page?.element ?? paper, zoom);
	if (verticalRuler) {
		if (printed && page?.pageHeight) {
			verticalRuler.hidden = false;
			updateVerticalRuler(
				verticalRuler,
				{
					pageHeight: page.pageHeight,
					marginTop: page.marginTop ?? 0,
					marginBottom: page.marginBottom ?? 0,
				},
				zoom,
			);
			placeVerticalRuler(verticalRuler, page.element, zoom);
		} else {
			verticalRuler.hidden = true;
		}
	}
}

/**
 * Calls `sync` when the canvas or what it shows changes size without a change in the document: a
 * pane opening, the window resized, another look, a page laid out anew. Ends with the elements.
 */
export function watchRulerSurface(canvas: HTMLElement, sync: () => void): () => void {
	if (typeof ResizeObserver === 'undefined') return () => undefined;
	const observer = new ResizeObserver(sync);
	for (const element of [canvas, ...canvas.querySelectorAll('.dve-paper, .dve-print-pages')])
		observer.observe(element);
	return () => observer.disconnect();
}
