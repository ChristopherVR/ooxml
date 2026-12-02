import { parseColor, staticPdfText, type PdfFontSet, type PdfVectorPage } from '../../pdf/write';
import {
	pageHeaderFooter,
	renderHeaderFooterRuns,
	PRINT_MARGINS,
	type HeaderFooterContext,
	type PrintLayout,
	type Worksheet,
} from '..';

export function paintPrintHeaders(
	page: PdfVectorPage,
	sheet: Worksheet,
	layout: PrintLayout,
	physicalPage: number,
	context: Omit<HeaderFooterContext, 'page' | 'pages' | 'sheet'>,
	fonts: PdfFontSet,
	warn: (message: string) => void,
	calcProfile = false,
	firstNumber?: number,
): void {
	const setup = sheet.pageSetup ?? {};
	const number =
		(firstNumber ?? (calcProfile ? setup.firstPageNumber || 1 : (setup.firstPageNumber ?? 1))) +
		physicalPage -
		1;
	const bands = pageHeaderFooter(setup, physicalPage, number);
	const alignMargins = setup.alignWithMargins === false ? PRINT_MARGINS : layout.margins;
	const left = alignMargins.left * 96;
	const right = layout.paperWidth - alignMargins.right * 96;
	const scale = (96 / 72) * (setup.scaleWithDoc === false ? 1 : layout.scale);
	const defaultSize = calcProfile ? 10 : 11;
	const defaultFamily = calcProfile ? 'Arial' : 'Calibri';
	for (const kind of ['header', 'footer'] as const) {
		if (!bands[kind]) continue;
		const { sections } = renderHeaderFooterRuns(bands[kind], {
			...context,
			page: number,
			pages: Math.max(1, layout.pages.length),
			sheet: sheet.name,
		});
		for (const alignment of ['left', 'center', 'right'] as const) {
			const lines: {
				text: ReturnType<typeof staticPdfText>;
				color: string;
				size: number;
				shift: number;
				decoration: boolean;
			}[][] = [[]];
			for (const run of sections[alignment]) {
				if (run.picture) {
					warn('A header or footer picture was left out.');
					continue;
				}
				const { style } = run;
				const script = style.superscript || style.subscript;
				const size = (style.size ?? defaultSize) * scale * (script ? 0.7 : 1);
				const parts = run.text.split(/\r\n|\r|\n/);
				for (const [index, value] of parts.entries()) {
					if (index) lines.push([]);
					if (!value) continue;
					const text = staticPdfText(
						value,
						{
							family: style.font ?? defaultFamily,
							size,
							bold: !!style.bold,
							italic: !!style.italic,
						},
						fonts,
					);
					if (text.missingGlyphs) warn('Some header or footer characters have no available font.');
					lines.at(-1)!.push({
						text,
						color: style.color ?? '#000000',
						size,
						shift: style.superscript ? -size / 3 : style.subscript ? size / 4 : 0,
						decoration: !!(style.underline || style.doubleUnderline),
					});
				}
			}
			const heights = lines.map(
				(line) => Math.max(defaultSize * scale, ...line.map((run) => run.size)) * 1.2,
			);
			let top =
				kind === 'header'
					? layout.margins.header * 96
					: layout.paperHeight -
						layout.margins.footer * 96 -
						heights.reduce((total, height) => total + height, 0);
			for (const [index, line] of lines.entries()) {
				const width = line.reduce((total, run) => total + run.text.width, 0);
				let x =
					alignment === 'center'
						? (left + right - width) / 2
						: alignment === 'right'
							? right - width
							: left;
				const height = heights[index]!;
				for (const run of line) {
					const color = parseColor(run.color);
					page.fillColor(color?.r ?? 0, color?.g ?? 0, color?.b ?? 0);
					const y = top + height * 0.8 + run.shift;
					run.text.paint(page, x, y);
					if (run.decoration) {
						page.rect(x, y + run.size * 0.1, run.text.width, run.size * 0.06);
						page.op('f');
					}
					x += run.text.width;
				}
				top += height;
			}
		}
	}
}
