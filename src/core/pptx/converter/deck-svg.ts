import { at } from '../../geometry/indexed';
import { needsBidi } from '../../text/bidi-scan';
import { designTextWidthEm } from '../../text/font-metrics/advance-width';
import { assertWholePresentation } from '../core/core/runtime/slide-selection';
import type { ChartPptxElement, PptxElement } from '../core/types/elements';
import type { TextSegment } from '../core/types/text';
import type { PptxData } from '../core/types/presentation';
import { buildFieldSubstitutionContext } from '../core/utils/field-context';
import { flattenElementsDeep, MAX_ELEMENT_DEPTH } from '../core/utils/flatten-elements';
import { substituteFieldText } from '../core/utils/text-field-substitution';
import { deckPictureInliner, inlineSlidePictures } from './deck-svg-pictures';
import { usesStaticChart } from './static-chart-types';
import { svgEffects } from './svg-effects';
import { svgObjects } from './svg-objects';
import { svgDecorationStyle } from './svg-decoration-style';
import { drawPlacedLine } from './svg-placed-line';
import { unpaintedFormatting, type SvgWarningKind } from './svg-unpainted';
import { svgVerticalText } from './svg-vertical-text';
import { withoutIllegalXml } from './svg-xml';
import { SvgExporter, TOO_DEEP, TOO_SLOW, type SvgMarkupLimits } from './SvgExporter';

/** What one exported slide, and all of them together, may hold. */
const SLIDE_ELEMENTS = 250_000;
const SLIDE_CHARACTERS = 128 * 1024 * 1024;
const DECK_ELEMENTS = 2_000_000;
const DECK_CHARACTERS = 512 * 1024 * 1024;

/** How long an export draws unless the caller says otherwise. */
const TIME_LIMIT_MS = 5 * 60_000;
/** Text is measured often: the clock is read once in this many times. */
const MEASURES_PER_LOOK = 256;

const isEquation = ({ equationXml }: TextSegment) => equationXml !== undefined;

/** The objects without the groups nested deeper than the passes over a slide can follow. */
function withoutDeepGroups(
	elements: readonly PptxElement[],
	onDropped: () => void,
	depth = 0,
): PptxElement[] {
	return elements.flatMap((element) => {
		if (element.type !== 'group' || !Array.isArray(element.children)) return [element];
		if (depth < MAX_ELEMENT_DEPTH)
			return [{ ...element, children: withoutDeepGroups(element.children, onDropped, depth + 1) }];
		onDropped();
		return [];
	});
}

export interface DeckSvgOptions {
	/** Include hidden slides. Default `false`; a slide named in `slideIndices` still needs it. */
	includeHidden?: boolean | undefined;
	/** Deck positions to export (0-based). If omitted, all slides are exported. */
	slideIndices?: readonly number[] | undefined;
	/** Font of text that names none. Default: the theme's body font. */
	defaultFontFamily?: string | undefined;
	/** Size, in CSS pixels, of text that names none. */
	defaultFontSize?: number | undefined;
	/** The date that date and time fields show. Default: now. */
	now?: Date | undefined;
	/**
	 * Becomes part of every id in the files, so that the slides of several decks can be placed in one page.
	 * ASCII letters, digits, `_` and `-`; any other character is a RangeError.
	 */
	idPrefix?: string | undefined;
	/** Lower limits for the markup, for tests and hosts with less memory. */
	limits?: Partial<SvgMarkupLimits> | undefined;
	/**
	 * How long the export may draw, in milliseconds. Objects that are not drawn by then are left out,
	 * with a warning. Default: five minutes; `Infinity` for no limit.
	 */
	timeLimitMs?: number | undefined;
}

/** Something on the slides that the SVG leaves out or draws differently. */
export interface DeckSvgWarning {
	message: string;
	/**
	 * `missing`: content the file lacks, shows as a stand-in or cannot be read as authored.
	 * `approximated`: the content is there and looks different, such as a shape without its glow.
	 */
	kind: SvgWarningKind;
	/** Slide numbers, counted from 1. */
	slides: number[];
}

export interface DeckSvgResult {
	/** One SVG document per exported slide. */
	svgs: string[];
	/** The deck position (0-based) of each document in `svgs`. */
	slideIndices: number[];
	warnings: DeckSvgWarning[];
}

/** The drawing behind the `exportDeckSvg` of `export-deck-svg.ts`, which loads it on demand. */
export async function exportDeckSvg(
	data: PptxData,
	options: DeckSvgOptions = {},
): Promise<DeckSvgResult> {
	assertWholePresentation(data, 'export');
	const wanted = options.slideIndices && new Set(options.slideIndices);
	const slideIndices = data.slides.flatMap((slide, index) =>
		(wanted && !wanted.has(index)) || (slide.hidden && !options.includeHidden) ? [] : [index],
	);
	const drawn = slideIndices.flatMap((index) =>
		flattenElementsDeep(at(data.slides, index).elements).filter((element) => !element.hidden),
	);
	const prefix = options.idPrefix ?? '';
	if (/[^\w-]/u.test(prefix))
		throw new RangeError('An SVG id prefix may hold only letters, digits, "_" and "-"');
	const [charts, tables, equations] = await Promise.all([
		drawn.some(usesStaticChart) ? import('./static-chart') : undefined,
		drawn.some((element) => element.type === 'table' && element.tableData?.tableStyleId)
			? import('./static-table-style')
			: undefined,
		drawn.some((element) => 'textSegments' in element && element.textSegments?.some(isEquation))
			? import('./static-equation')
			: undefined,
	]);

	const warnings = new Map<string, DeckSvgWarning>();
	const now = options.now ?? new Date();
	const theme = data.theme;
	const objects = svgObjects(data);
	const left = {
		elements: options.limits?.elements ?? DECK_ELEMENTS,
		characters: options.limits?.characters ?? DECK_CHARACTERS,
	};
	const svgs: string[] = [];
	/** Loaded with the first slide that has right-to-left text. */
	let directions: typeof import('./svg-line-direction') | undefined;
	let slideNumber = 0;
	const warn = (message: string, kind: SvgWarningKind = 'missing'): undefined => {
		const entry = warnings.get(message) ?? { message, kind, slides: [] };
		if (!entry.slides.includes(slideNumber)) entry.slides.push(slideNumber);
		warnings.set(message, entry);
	};
	const inline = deckPictureInliner(warn);
	const deadline = Date.now() + (options.timeLimitMs ?? TIME_LIMIT_MS);
	const outOfTime = () => Date.now() >= deadline;
	let measures = 0;
	/** Stops a text that takes too long to lay out; its object is then left out. */
	const lookAtClock = () => {
		if (++measures % MEASURES_PER_LOOK === 0 && outOfTime()) throw new Error('Out of time');
	};

	for (const index of slideIndices) {
		slideNumber = index + 1;
		let charted = 0;
		const whole = at(data.slides, index);
		const source = { ...whole, elements: withoutDeepGroups(whole.elements, () => warn(TOO_DEEP)) };
		const namespace = prefix ? `${prefix}-${index}` : index;
		const late = outOfTime();
		if (late && (source.elements.length > 0 || source.backgroundImage)) warn(TOO_SLOW);
		// A picture address that was not read into data must never reach the file.
		const pictured = late
			? { ...source, elements: [], backgroundImage: undefined }
			: await inlineSlidePictures(source, inline);
		let slide = pictured;
		try {
			slide = tables?.withStaticTableStyles(pictured, data, warn) ?? pictured;
		} catch {
			warn('Table styles could not be read and were left out.');
		}
		const fields = buildFieldSubstitutionContext({
			slide: source,
			headerFooter: data.headerFooter,
			customProperties: data.customProperties,
			firstSlideNumber: data.firstSlideNumber,
			now,
		});
		let used = { elements: 0, characters: 0 };
		const draw = () =>
			SvgExporter.exportSlide(slide, data.width, data.height, {
				defaultFontFamily: options.defaultFontFamily ?? theme?.fontScheme?.minorFont?.latin,
				defaultFontSize: options.defaultFontSize,
				hyperlinkColor: theme?.colorScheme?.hlink ?? data.themeColorMap?.hlink,
				physicalTextSize: true,
				forBrowser: true,
				decorationStyle: svgDecorationStyle,
				placedLine: (line, measure, drawRuns) =>
					drawPlacedLine(line, measure, drawRuns, directions?.displayOrder),
				markDirections: directions?.markLineDirections,
				verticalText: svgVerticalText,
				effects: svgEffects,
				objects,
				outOfTime,
				...(equations && {
					equation: (source, size, scale) =>
						equations.drawPptxEquation(source, size, scale) ??
						warn('An equation could not be drawn.'),
				}),
				idNamespace: namespace,
				wrapSmartArtLabels: true,
				// NaN (a font or character without measured advances) keeps the exporter's own tables.
				measureText: (text, { family, size, bold }) => {
					lookAtClock();
					return (designTextWidthEm(text, family.split(',')[0] ?? '', bold) ?? Number.NaN) * size;
				},
				// The measured advances are those of the upright faces.
				knowsTextWidth: (text, { family, bold, italic }) =>
					!italic && designTextWidthEm(text, family.split(',')[0] ?? '', bold) !== undefined,
				fieldText: (segment) =>
					substituteFieldText(segment.text, segment.fieldType, fields, segment.style.language),
				chartSvg: (element: ChartPptxElement) => {
					if (!charts || !usesStaticChart(element))
						return warn('A chart is drawn in a simplified form.');
					// The painter numbers its paints across the process; the same slide should always
					// give the same file, so its charts are numbered within the slide.
					const chart = `$1chart-${namespace}-${++charted}-`;
					let svg: string | undefined;
					try {
						svg = charts.renderStaticChart(element, theme);
					} catch {
						// The exporter's own plain drawing follows.
					}
					if (svg === undefined) return warn('A chart is drawn in a simplified form.');
					return svg.replace(/(\bid="|url\(#)xlsx-chart-\d+-/gu, chart);
				},
				limits: {
					elements: Math.min(SLIDE_ELEMENTS, left.elements),
					characters: Math.min(SLIDE_CHARACTERS, left.characters),
				},
				onUsed: (taken) => {
					used = taken;
				},
				onPlaceholder: (kind) => warn(`A placeholder stands in for an object (${kind}).`),
				onUnpainted: warn,
				onElement: (element) => {
					for (const { message, kind } of unpaintedFormatting(element)) warn(message, kind);
				},
			});
		let svg = draw();
		if (!directions && (needsBidi(svg) || svg.includes('direction="rtl"'))) {
			directions = await import('./svg-line-direction');
			charted = 0;
			svg = draw();
		}
		left.elements -= used.elements;
		left.characters -= used.characters;
		// Charts and equations write their own text.
		svgs.push(withoutIllegalXml(svg));
	}
	return { svgs, slideIndices, warnings: [...warnings.values()] };
}
