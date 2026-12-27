import { PdfVectorPage, staticPdfText, wrapPdfText } from '../../pdf/write';
// Public types from the entry, as in write-pages.ts: the declaration bundle keeps them as imports, so
// a host's own PdfFontSet (a class with private fields) is the same type.
import type { PdfFontSet, PdfOutlineItem, PdfStructElement } from 'ooxml-core/pdf/write';
import type { PptxCoreProperties } from '../core/types';
import { directions, lineWidth } from './directions';
import { finishPresentationPdf } from './write-pages';

interface OutlineSlide {
	index: number;
	title: string;
	body: readonly { text: string; level: number }[];
}

/** Flow the viewer's outline paragraphs onto paper. Keep the slide numbers
 * from the original deck even for ranges and reordered shows. Right-to-left text needs
 * `preparePptxPdfOutline` first. */
export function writePptxPdfOutline(options: {
	slides: Iterable<OutlineSlide>;
	fonts: PdfFontSet;
	width: number;
	height: number;
	title?: string | undefined;
	properties?: PptxCoreProperties | undefined;
	pdfA?: boolean | undefined;
	tagged?: boolean | undefined;
	signal?: AbortSignal | undefined;
	onMissingGlyphs(index: number): void;
}) {
	const { fonts, width, height } = options;
	const directed = directions();
	if (!Number.isFinite(width + height) || Math.min(width, height) < 144)
		throw new RangeError('Invalid outline paper size.');
	const pages: PdfVectorPage[] = [];
	const bookmarks: PdfOutlineItem[] = [];
	const structure: PdfStructElement | undefined = options.tagged
		? { type: 'Document', kids: [] }
		: undefined;
	const margin = 36;
	let y = height;
	function pageFor(room: number) {
		if (y + room > height - margin) {
			if (pages.length >= 10000) throw new RangeError('The presentation outline is too long.');
			const page = new PdfVectorPage(width, height);
			page.concat([1, 0, 0, -1, 0, height]);
			pages.push(page);
			y = margin;
		}
		return pages[pages.length - 1]!;
	}
	for (const slide of options.slides) {
		if (options.signal?.aborted) throw new DOMException('Export cancelled', 'AbortError');
		const heading = `${slide.index + 1}. ${slide.title}`.trim();
		const dest = { page: pageFor(slide.body.length ? 42 : 22), x: margin, y: height - y };
		bookmarks.push({ title: heading, dest });
		const section: PdfStructElement = { type: 'Sect', kids: [] };
		structure?.kids.push(section);
		function paragraph(value: string, indent: number, heading: boolean) {
			const style = { family: 'Calibri', size: heading ? 15 : 12, bold: heading };
			const pitch = heading ? 21 : 16;
			const x = margin + Math.min(indent, (width - 2 * margin) / 2);
			const lines = wrapPdfText(value, width - x - margin, (text) => lineWidth(text, style, fonts));
			const rtl = directed?.firstStrongDirection(value) === 'rtl';
			const lineOf = directed?.bidiPdfLines(value, rtl ? 'rtl' : 'ltr', fonts);
			const role = heading ? 'H1' : 'P';
			const item: PdfStructElement = { type: role, kids: [] };
			if (structure) section.kids.push(item);
			for (const line of lines) {
				const page = pageFor(pitch);
				const run = lineOf?.(line, style) ?? staticPdfText(line, style, fonts);
				if (structure) item.kids.push({ page, mcid: page.beginMarked(role) });
				run.paint(page, rtl ? width - x - run.width : x, y + style.size);
				if (structure) page.endMarked();
				if (run.missingGlyphs) options.onMissingGlyphs(slide.index);
				y += pitch;
			}
		}
		paragraph(heading, 0, true);
		for (const row of slide.body)
			if (row.text.trim()) paragraph(row.text, 18 + row.level * 14, false);
		y += 9;
	}
	if (!pages.length) throw new RangeError('No slides selected.');
	return finishPresentationPdf(
		pages,
		bookmarks,
		{
			...(options.properties && { properties: options.properties }),
			...(options.title && { title: options.title }),
			...(options.pdfA && { pdfA: true }),
		},
		structure,
	);
}
