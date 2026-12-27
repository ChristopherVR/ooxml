import {
	collectSvgImages,
	parseSvgMarkup,
	pdfDataPictureResource,
	renderPdfSlideScene,
	type PdfFontSet,
	type PdfImageResource,
	type PdfVectorPage,
} from '../../pdf/write';
import { SvgExporter } from '../converter/index';
import { formatDatePicture } from '../../text';
import type { PptxData, PptxSlide } from '../core/types';
import { buildFieldSubstitutionContext } from '../core/utils/field-context';
import { printPageElements } from '../core/utils/print-page-elements';
import { substituteFieldText } from '../core/utils/text-field-substitution';
import { directions, drawDirected, lineWidth } from './directions';
import { POINTS_PER_PIXEL } from './page-layout';
import { withDirectedText } from './scene-text';

interface PrintFieldOptions {
	page: PdfVectorPage;
	data: PptxData;
	index: number;
	sheetNumber: number;
	isNotes: boolean;
	fonts: PdfFontSet;
	now: Date;
	onOmitted: (reason: string) => void;
	preparePictures?: ((slide: PptxSlide) => Promise<PptxSlide>) | undefined;
	preparedImages?: ReadonlyMap<string, PdfImageResource>;
}

export async function paintPptxPrintFields({
	page,
	data,
	index,
	sheetNumber,
	isNotes,
	fonts,
	now,
	onOmitted,
	preparePictures,
	preparedImages,
}: PrintFieldOptions): Promise<void> {
	const slide = data.slides[index]!;
	const elements = printPageElements(data, slide, isNotes);
	if (!elements.length) return;
	const printable = {
		id: slide.id,
		rId: slide.rId,
		slideNumber: slide.slideNumber,
		elements,
		backgroundColor: 'none',
	};
	const printableSlide = preparePictures ? await preparePictures(printable) : printable;
	const fields = buildFieldSubstitutionContext({
		slide,
		customProperties: data.customProperties,
		firstSlideNumber: data.firstSlideNumber,
		now,
	});
	if (!isNotes) {
		fields.slideNumber = sheetNumber;
		delete fields.firstSlideNumber;
	}
	const svg = await parseSvgMarkup(
		await drawDirected(() =>
			SvgExporter.exportSlide(
				printableSlide,
				page.width / POINTS_PER_PIXEL,
				page.height / POINTS_PER_PIXEL,
				{
					physicalTextSize: true,
					textPaths: false,
					measureText: (text, style) => lineWidth(text, style, fonts),
					markDirections: directions()?.markLineDirections,
					fieldText: (segment) => {
						// This field stores the last display value, rather than a fixed date.
						// Keep the unambiguous ISO picture PowerPoint recorded on the master.
						if (segment.fieldType?.toLowerCase() === 'datetimefigureout')
							return /^\d{4}-\d{2}-\d{2}$/u.test(segment.text)
								? formatDatePicture(now, 'yyyy-MM-dd')
								: now.toLocaleDateString(segment.style.language);
						return substituteFieldText(
							segment.text,
							segment.fieldType,
							fields,
							segment.style.language,
						);
					},
				},
			),
		),
	);
	if (!svg) return;
	const images = new Map<string, PdfImageResource>();
	for (const href of collectSvgImages(svg)) {
		if (!images.has(href)) {
			const resource = preparedImages?.get(href) ?? pdfDataPictureResource(href);
			if (resource) images.set(href, resource);
		}
	}
	const scene = await withDirectedText({
		fonts,
		items: [
			{
				kind: 'svg',
				svg,
				images,
				matrix: [POINTS_PER_PIXEL, 0, 0, POINTS_PER_PIXEL, 0, 0],
				clips: [],
				alpha: 1,
				omitUnsupportedLayers: true,
			},
		],
	});
	for (const reason of renderPdfSlideScene(page, scene).omitted) onOmitted(reason);
}
