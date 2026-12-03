import { parseColor, staticPdfText, type PdfFontSet, type PdfVectorPage } from '../../pdf/write';
import { fontFamilyName } from '../layout/style-view';
import type { Font, ThemePalette } from '../model';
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
	workbookFont?: { font: Font; theme: ThemePalette },
): number {
	const setup = sheet.pageSetup ?? {};
	const number =
		(firstNumber ?? (calcProfile ? setup.firstPageNumber || 1 : (setup.firstPageNumber ?? 1))) +
		physicalPage -
		1;
	const bands = pageHeaderFooter(setup, physicalPage, number);
	const alignMargins = setup.alignWithMargins === false ? PRINT_MARGINS : layout.margins;
	const zoom = setup.scaleWithDoc === false ? 1 : layout.scale;
	const scale = (96 / 72) * zoom;
	const defaultSize = calcProfile ? (workbookFont?.font.size ?? 10) : 11;
	const defaultFamily = calcProfile
		? workbookFont && workbookFont.font.name
			? fontFamilyName(workbookFont.font, workbookFont.theme)
			: 'Arial'
		: 'Calibri';
	const twips = 15;
	const deviceUnit = zoom / twips;
	// Calc's header engine works in whole twips and measures from inclusive sheet edges.
	const physicalTwips = (pixels: number) => Math.round(pixels * twips);
	const atZoom = (position: number) => Math.floor(position / zoom + 1e-9);
	const near = (margin: number) => atZoom(physicalTwips(margin * 96)) * deviceUnit;
	const far = (extent: number, margin: number) =>
		atZoom(physicalTwips(extent) - physicalTwips(margin * 96) - 1);
	const left = calcProfile ? near(alignMargins.left) : alignMargins.left * 96;
	const right = calcProfile
		? (far(layout.paperWidth, alignMargins.right) + 1) * deviceUnit
		: layout.paperWidth - alignMargins.right * 96;
	const headerTop = calcProfile ? near(layout.margins.header) : layout.margins.header * 96;
	const footerBottom = calcProfile
		? (far(layout.paperHeight, layout.margins.footer) - 1) * deviceUnit
		: layout.paperHeight - layout.margins.footer * 96;
	let bodyInset = 0;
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
				text: ReturnType<typeof staticPdfText> | undefined;
				color: string;
				size: number;
				ascent: number;
				descent: number;
				shift: number;
				decoration: boolean;
			}[][] = [[]];
			for (const run of sections[alignment]) {
				if (run.picture) {
					warn('A header or footer picture was left out.');
					if (!calcProfile) continue;
				}
				const { style } = run;
				const script = style.superscript || style.subscript;
				const size = (style.size ?? defaultSize) * scale * (script ? 0.7 : 1);
				const family = style.font ?? defaultFamily;
				const bold = style.bold ?? (calcProfile && !!workbookFont?.font.bold);
				const italic = style.italic ?? (calcProfile && !!workbookFont?.font.italic);
				const face = calcProfile && fonts.has(family) && fonts.pick(family, bold, italic, '')?.font;
				const ascent = face
					? Math.round((face.ascent / face.unitsPerEm) * (size / deviceUnit)) * deviceUnit
					: size * 0.905;
				const descent = face
					? Math.floor((-face.descent / face.unitsPerEm) * (size / deviceUnit)) * deviceUnit
					: size * 0.212;
				const parts = run.text.split(/\r\n|\r|\n/);
				for (const [index, value] of parts.entries()) {
					if (index) lines.push([]);
					if (!value && !run.picture) continue;
					const text = value
						? staticPdfText(
								value,
								{
									family,
									size,
									bold,
									italic,
									...(calcProfile && {
										glyphPositionUnit: deviceUnit,
										roundGlyphPositions: 'truncateCumulative',
									}),
								},
								fonts,
							)
						: undefined;
					if (text?.missingGlyphs) warn('Some header or footer characters have no available font.');
					lines.at(-1)!.push({
						text,
						color: style.color ?? '#000000',
						size,
						ascent,
						descent,
						shift: style.superscript ? -size / 3 : style.subscript ? size / 4 : 0,
						decoration: !!(style.underline || style.doubleUnderline),
					});
				}
			}
			const lineMetrics = lines.map((line) => {
				const nominal = Math.max(defaultSize * scale, ...line.map((run) => run.size));
				if (!calcProfile || !line.length)
					return { nominal, height: nominal * 1.2, ascent: nominal * 0.96 };
				const ascent = Math.max(...line.map((run) => run.ascent));
				const descent = Math.max(...line.map((run) => run.descent));
				return { nominal, height: ascent + descent, ascent };
			});
			const contentHeight = lineMetrics.reduce((total, line) => total + line.height, 0);
			if (calcProfile && kind === 'header' && lines.some((line) => line.length)) {
				const nominalHeight = lineMetrics.reduce((total, line) => total + line.nominal, 0);
				// Calc preserves the imported distance from the header to the sheet body.
				if ((layout.margins.top - layout.margins.header) * 96 >= nominalHeight)
					bodyInset = Math.max(bodyInset, contentHeight - nominalHeight);
			}
			let top = kind === 'header' ? headerTop : footerBottom - contentHeight;
			for (const [index, line] of lines.entries()) {
				const width = line.reduce((total, run) => total + (run.text?.width ?? 0), 0);
				let x =
					alignment === 'center'
						? (left + right - width) / 2
						: alignment === 'right'
							? right - width
							: left;
				if (calcProfile) x = Math.round(x / deviceUnit) * deviceUnit;
				const metrics = lineMetrics[index]!;
				for (const run of line) {
					if (!run.text) continue;
					const color = parseColor(run.color);
					page.fillColor(color?.r ?? 0, color?.g ?? 0, color?.b ?? 0);
					const y = top + metrics.ascent + run.shift;
					run.text.paint(page, x, y);
					if (run.decoration) {
						page.rect(x, y + run.size * 0.1, run.text.width, run.size * 0.06);
						page.op('f');
					}
					x += run.text.width;
				}
				top += metrics.height;
			}
		}
	}
	return bodyInset;
}
