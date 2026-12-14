import {
	collectSvgImages,
	parseSvgMarkup,
	pdfDataPictureResource,
	renderPdfSlideScene,
	staticPdfText,
	type PdfFontSet,
	type PdfImageResource,
	type PdfVectorPage,
} from '../../pdf/write';
import { SvgExporter } from '../converter/index';
import { formatDatePicture } from '../../text';
import { isNotesArtworkTextBox } from '../core/core/runtime/notes-body-shapes';
import type { PptxData, PptxElement, PptxHeaderFooterFlags, PptxSlide } from '../core/types';
import { buildFieldSubstitutionContext } from '../core/utils/field-context';
import { substituteFieldText } from '../core/utils/text-field-substitution';
import { POINTS_PER_PIXEL } from './page-layout';

const fieldFlag = {
	hdr: 'hasHeader',
	ftr: 'hasFooter',
	dt: 'hasDateTime',
	sldnum: 'hasSlideNumber',
} as const satisfies Record<string, keyof PptxHeaderFooterFlags>;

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

function hasFrame(element: PptxElement): boolean {
	return (
		element.width > 0 &&
		element.height > 0 &&
		Number.isFinite(element.x + element.y + element.width + element.height)
	);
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
	const master = isNotes ? data.notesMaster : data.handoutMaster;
	const masterElements = master?.elements ?? [];
	// Notes pages opt into fields by carrying a corresponding local placeholder.
	const source = isNotes ? (slide.notesShapes ?? []) : masterElements;
	const hasNotesBody =
		isNotes && source.some((shape) => shape.placeholderType?.toLowerCase() === 'body');
	// Legacy decks may use an unmarked shape as the notes body. Avoid printing it twice.
	const hasSpeakerNotes = Boolean(slide.notes || slide.notesSegments?.some(({ text }) => text));
	const elements: PptxElement[] =
		isNotes && slide.notesShowMasterShapes !== false
			? masterElements.filter(
					(element) => !element.placeholderType && !element.hidden && hasFrame(element),
				)
			: [];
	for (const element of source) {
		const role = element.placeholderType?.toLowerCase();
		if (element.hidden) continue;
		if (!role) {
			if (
				hasFrame(element) &&
				(!isNotes ||
					hasNotesBody ||
					!hasSpeakerNotes ||
					element.type === 'picture' ||
					isNotesArtworkTextBox(element.rawXml))
			)
				elements.push(element);
			continue;
		}
		if (!Object.hasOwn(fieldFlag, role)) continue;
		const flag = fieldFlag[role as keyof typeof fieldFlag];
		if (master?.headerFooter?.[flag] === false) continue;
		if (element.type !== 'shape' && element.type !== 'text') continue;
		const inherited = masterElements.find((item) => item.placeholderType?.toLowerCase() === role);
		const frame = hasFrame(element) ? element : inherited;
		if (!frame || !hasFrame(frame)) continue;
		const base = inherited?.type === 'shape' || inherited?.type === 'text' ? inherited : undefined;
		const textStyle = hasFrame(element)
			? { ...base?.textStyle, ...element.textStyle }
			: base?.textStyle;
		const text = element.text || base?.text || '';
		let textSegments = element.text ? element.textSegments : base?.textSegments;
		// Inherited notes fields can carry a cached value but no local geometry or resolved style.
		if (
			isNotes &&
			frame !== element &&
			textSegments?.length === 1 &&
			base?.textSegments?.length === 1
		)
			textSegments = [{ ...textSegments[0]!, style: base.textSegments[0]!.style }];
		if (!text && !textSegments?.some((segment) => segment.text || segment.fieldType)) continue;
		elements.push({
			...element,
			x: frame.x,
			y: frame.y,
			width: frame.width,
			height: frame.height,
			text,
			textStyle,
			textSegments,
		});
	}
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
		SvgExporter.exportSlide(
			printableSlide,
			page.width / POINTS_PER_PIXEL,
			page.height / POINTS_PER_PIXEL,
			{
				physicalTextSize: true,
				textPaths: false,
				measureText: (text, style) => staticPdfText(text, style, fonts).width,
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
	);
	if (!svg) return;
	const images = new Map<string, PdfImageResource>();
	for (const href of collectSvgImages(svg)) {
		if (!images.has(href)) {
			const resource = preparedImages?.get(href) ?? pdfDataPictureResource(href);
			if (resource) images.set(href, resource);
		}
	}
	const report = renderPdfSlideScene(page, {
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
	for (const reason of report.omitted) onOmitted(reason);
}
