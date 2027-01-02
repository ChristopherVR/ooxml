import { editableTextFieldIndices } from './text-field-editability';
import {
	ellipticalGradient,
	gradientFits,
	placeGradient,
	visioGradientArea,
} from './gradient-area';
import type { VisioGradientSpan } from './group-gradient';
import { visioPageGeometryScale } from './page-scale';
import { onlyStop, savedShapeGradient, secondStopGoesBack } from './saved-fill-gradient';
import { legacyFillGradient } from './legacy-fill-gradient';
import { cachedFillPattern } from './fill-pattern';
import { clampUnitInterval } from '../color/color-primitives';
import { themeEffects } from './theme-effects';
import { themeFontFamily } from './theme-font';
import { reportThemeEffects } from './theme-line';
import { lineCap, lineCompound } from './line-style';
import { linePattern } from './line-pattern';
import { sourcePaint } from './source-paint';
import { shapeShadow } from './shadow';
import { shapeEffects } from './effects';
import {
	hasUndrawnBevel,
	shapeBevel,
	shapeContour,
	shapeExtrusion,
	shapeRotation3d,
} from './bevel-3d';
import { themeSolid } from './theme-solid';
import { rootThemeSelected, type ThemeResources } from './theme-resolve';
import { textBackground } from './text-background';
import { characterExtras } from './text-character';
import { textFieldDisplay } from './text-field-display';
import type { VisioFieldContext } from './text-fields';
import { PAGE_NAME } from './background-fields';
import { eastAsian, measuredBullet } from './run-measures';
import { textRowParts, type MasterTextRows, type TextRowMarker } from './text-row-order';
import { reportIncompleteRow, textParagraphs, type ParagraphMarker } from './paragraphs';
import { VISIO_DEFAULT_TAB_SPACING } from './tab-stops';
import { decodeVisioPlainText } from './plain-text';
import type {
	VisioFillGradient,
	VisioGeometry,
	VisioMatrix,
	VisioStyle,
	VisioText,
	VisioTextField,
	VisioTextRun,
} from './model';
import { transform } from './geometry';
import { number, sectionRows, type Cells, type Report, type Sheet } from './sheet';

export interface Resources extends ThemeResources {
	colors: Map<string, string>;
	fonts: Map<string, string>;
	/** Page and document context for text fields, set per page by the parser. */
	fieldContext?: VisioFieldContext;
	/** The text rows of the masters, for one reading of the drawing. */
	masterTextRows?: MasterTextRows;
}
const PALETTE = [
	'#000000',
	'#ffffff',
	'#ff0000',
	'#00ff00',
	'#0000ff',
	'#ffff00',
	'#ff00ff',
	'#00ffff',
	'#800000',
	'#008000',
	'#000080',
	'#808000',
	'#800080',
	'#008080',
	'#c0c0c0',
	'#e6e6e6',
	'#cdcdcd',
	'#b3b3b3',
	'#9a9a9a',
	'#808080',
	'#666666',
	'#4d4d4d',
	'#333333',
	'#1a1a1a',
];
export function color(
	cells: Cells,
	name: string,
	fallback: string,
	resources: Resources,
	report: Report,
): string {
	const value = cells.get(name)?.value;
	if (value === undefined) return fallback;
	if (/^#[0-9a-f]{6}$/i.test(value)) return value;
	if (/^\d+$/.test(value)) {
		const entry = resources.colors.get(value) ?? PALETTE[Number(value)];
		if (entry && /^#[0-9a-f]{6}$/i.test(entry)) return entry;
	}
	report('unsupported-color', `Cell ${name} uses an unresolved color; a default was used.`);
	return fallback;
}
const opacity = (value: number) => Math.max(0, Math.min(1, 1 - value));
export function shapeStyle(
	sheet: Sheet,
	resources: Resources,
	report: Report,
	width = number(sheet.cells, 'Width', 1),
	height = number(sheet.cells, 'Height', 1),
	geometry: readonly VisioGeometry[] = [],
	/** From the shape to the page, through all groups it is in. */
	toPage?: VisioMatrix,
	/** The group the fill gradient spans, once it is known. */
	span?: VisioGradientSpan,
): VisioStyle {
	const cells = sheet.cells,
		pattern = number(cells, 'FillPattern', 1, report);
	// Visio paints a fill gradient that is on over any fill pattern, 0 (no fill) included. A line
	// gradient needs a line: LinePattern 0 draws nothing.
	const stop = (paint: 'Fill' | 'Line') =>
		(rootThemeSelected(cells, resources)
			? onlyStop(sheet, paint, resources.rootSheet)
			: undefined) ?? (secondStopGoesBack(sheet, paint) ? 'none' : undefined);
	const fillStop = stop('Fill'),
		lineStop = stop('Line');
	const saved = (paint: 'Fill' | 'Line', turned?: VisioMatrix, over?: VisioGradientSpan) =>
		savedShapeGradient(
			sheet,
			width,
			height,
			(stops) => color(stops, 'GradientStopColor', '', resources, report),
			report,
			geometry,
			paint,
			turned,
			over,
		);
	const savedGradient = fillStop ? undefined : saved('Fill', toPage, span);
	// The classic gradients are the fill patterns 25 to 40. They span the sections without a fill too;
	// only the rectangular ones, which are drawn in the bounds of the fill, do not.
	const area =
		!savedGradient && pattern >= 25 && pattern <= 40
			? visioGradientArea(geometry, 'all', width, height)
			: undefined;
	const legacyGradient = savedGradient
		? undefined
		: legacyFillGradient(cells, area?.width ?? width, area?.height ?? height, (name) =>
				color(cells, name, '', resources, report),
			);
	// One that is too large is left out, with the notice for a gradient that is not drawn.
	const fitting = (gradient: VisioFillGradient | undefined) =>
		gradient &&
		gradientFits(
			gradient,
			visioPageGeometryScale(resources.pageCells ?? new Map(), () => {}),
		)
			? gradient
			: undefined;
	const fillGradient = fitting(
		savedGradient ??
			(legacyGradient && area
				? ellipticalGradient(placeGradient(legacyGradient, area), area)
				: legacyGradient),
	);
	const lineGradient =
		number(cells, 'LinePattern', 1) !== 0 && !lineStop ? fitting(saved('Line')) : undefined;
	const nothing = fillStop === 'nothing' || lineStop === 'nothing';
	const unfilled =
		nothing ||
		fillStop === 'none' ||
		(pattern === 0 && !fillGradient && number(cells, 'FillGradientEnabled', 0) !== 1);
	const fillPattern =
		fillGradient || fillStop
			? undefined
			: cachedFillPattern(cells, (name) => color(cells, name, '', resources, report));
	if (fillGradient || lineGradient)
		report(
			'unverified-gradient-raster',
			"Gradient colors may differ from Microsoft Visio's native rendering.",
		);
	// A custom pattern (254) is drawn, or reported, by `custom-patterns.ts`.
	if (pattern > 1 && pattern !== 254 && !fillGradient && !fillPattern)
		report(
			'unsupported-fill-pattern',
			`Fill pattern ${pattern} is approximated by its foreground color.`,
		);
	if (fillPattern && Math.abs(Math.sin(2 * number(cells, 'Angle', 0, report))) > 1e-10)
		report(
			'unverified-hatch-angle',
			'Native pixel equality for oblique hatch fills is not established.',
		);
	if (
		(!fillGradient && !fillStop && number(cells, 'FillGradientEnabled', 0, report)) ||
		(!lineGradient && !lineStop && number(cells, 'LineGradientEnabled', 0, report))
	)
		report(
			'unsupported-gradient',
			'Gradient fills and strokes are approximated with their foreground colors.',
		);
	if (lineGradient && (number(cells, 'BeginArrow', 0) || number(cells, 'EndArrow', 0)))
		report('unsupported-gradient-arrows', 'Arrow markers retain the solid line fallback color.');
	reportThemeEffects(cells, resources, report);
	const themedEffects = themeEffects(cells, resources);
	const shadow = shapeShadow(
		cells,
		(name, fallback) => color(cells, name, fallback, resources, report),
		report,
		themedEffects,
		resources.pageCells,
	);
	const effects = shapeEffects(
		cells,
		(name, fallback) => color(cells, name, fallback, resources, report),
		report,
		themedEffects,
	);
	const themedSolid = themeSolid(
		cells,
		resources,
		color(cells, 'FillForegnd', '#ffffff', resources, () => {}),
	);
	const bevel = shapeBevel(cells, themedSolid);
	const solidColor = (name: string, fallback: string) =>
		color(cells, name, fallback, resources, report);
	const extrusion = shapeExtrusion(cells, !!bevel, solidColor);
	const contour = shapeContour(cells, !!bevel, themedSolid, solidColor);
	const rotation3d = shapeRotation3d(cells);
	if (bevel || rotation3d)
		report(
			'approximated-3d',
			"3-D shapes are drawn with bevels, lights and materials measured on pictures of Visio, not with Visio's renderer: highlights can differ a little.",
		);
	if (hasUndrawnBevel(cells))
		report(
			'unsupported-bevel',
			'Bottom bevels are not drawn (Visio 16 shows no change on the front of a shape).',
		);
	const cap = lineCap(cells, report);
	// The geometry reader reports a bad value; here it is only shown to the user.
	const rounding = number(cells, 'Rounding', 0, () => {});
	const stopColor = (only: typeof fillStop) =>
		typeof only === 'object'
			? color(only, 'GradientStopColor', '#ffffff', resources, report)
			: undefined;
	return {
		fill: unfilled
			? 'none'
			: (stopColor(fillStop) ?? color(cells, 'FillForegnd', '#ffffff', resources, report)),
		...(fillGradient ? { fillGradient } : {}),
		...(fillPattern ? { fillPattern } : {}),
		...sourcePaint(cells, (name, fallback) => color(cells, name, fallback, resources, () => {})),
		lineColor: stopColor(lineStop) ?? color(cells, 'LineColor', '#000000', resources, report),
		...(lineGradient ? { lineGradient } : {}),
		lineWidth: Math.max(0, number(cells, 'LineWeight', 0.01, report)),
		...(cap === undefined ? {} : { lineCap: cap }),
		...lineCompound(cells),
		...linePattern(cells, report, cap),
		...((nothing || lineStop === 'none') && { linePattern: 0 }),
		// The stops of a gradient carry their own transparency: Visio ignores FillForegndTrans.
		fillOpacity:
			fillGradient || fillPattern ? 1 : opacity(number(cells, 'FillForegndTrans', 0, report)),
		lineOpacity: lineGradient || lineStop ? 1 : opacity(number(cells, 'LineColorTrans', 0, report)),
		startArrow: number(cells, 'BeginArrow', 0, report),
		endArrow: number(cells, 'EndArrow', 0, report),
		startArrowSize: number(cells, 'BeginArrowSize', 2, report),
		endArrowSize: number(cells, 'EndArrowSize', 2, report),
		...(rounding > 0 && rounding <= 100 ? { rounding } : {}),
		...(shadow ? { shadow } : {}),
		...effects,
		...(bevel ? { bevel } : {}),
		...(extrusion ? { extrusion } : {}),
		...(contour ? { contour } : {}),
		...(rotation3d ? { rotation3d } : {}),
	};
}
const literalFont = (value: string | undefined, resources: Resources): string | undefined =>
	(value
		? (resources.fonts.get(value) ??
			(!/^\d+$/.test(value) && value !== 'Themed' ? value.replace(/^"|"$/g, '') : undefined))
		: undefined) || undefined;
/**
 * A `Themed` font where no font theme is selected (FontSchemeIndex 0 on the shape, or inherited
 * from a page that has none) is the font of the verified No Style root, as for root paint
 * (MS-VSDX 2.4.4.58). A selected font scheme resolves through `theme-font.ts`.
 */
function rootFont(themeCells: Cells, resources: Resources): string | undefined {
	const index = (cells: Cells | undefined) => {
		const value = cells?.get('FontSchemeIndex')?.value;
		return value !== undefined && /^\d+$/.test(value) ? Number(value) : undefined;
	};
	const local = index(themeCells);
	const selected =
		local !== undefined && local !== 65534 ? local : (index(resources.pageCells) ?? 0);
	if (selected !== 0 || !resources.rootSheet) return undefined;
	return literalFont(
		sectionRows(resources.rootSheet, 'Character')[0]?.cells.get('Font')?.value,
		resources,
	);
}
/** The family and whether it is a guess (a missing or unresolved font cell reads as Arial). */
function fontOf(
	cells: Cells,
	resources: Resources,
	themeCells: Cells,
): { family: string; assumed: boolean } {
	const value = cells.get('Font')?.value;
	const family =
		literalFont(value, resources) ??
		(value === 'Themed'
			? (themeFontFamily(themeCells, resources) ?? rootFont(themeCells, resources))
			: undefined);
	return { family: family ?? 'Arial', assumed: !family };
}
const assumedFonts = new WeakSet<VisioText>();
/**
 * True when a font of this parsed text is a guess: its cell was missing, or themed by a font
 * scheme this parser does not resolve. Anything that needs real metrics must not use it.
 */
export const visioFontAssumed = (text: VisioText): boolean => assumedFonts.has(text);
function runStyle(
	cells: Cells,
	resources: Resources,
	report: Report,
	themeCells: Cells,
): Omit<VisioTextRun, 'text'> {
	const bits = number(cells, 'Style', 0, report);
	const transparency = clampUnitInterval(number(cells, 'ColorTrans', 0, report));
	const fontFamily = fontOf(cells, resources, themeCells).family;
	// Visio looks for the font, then for these two, whatever the letters are (`second-font-native.md`).
	// 0 is none, not the first font of the drawing.
	const fallbackFont = ['AsianFont', 'ComplexScriptFont']
		.map((name) => cells.get(name)?.value)
		.map((value) => (value === '0' ? undefined : literalFont(value, resources)))
		.find((name) => name && name.toLowerCase() !== fontFamily.toLowerCase());
	return {
		fontFamily,
		...(fallbackFont ? { fallbackFont } : {}),
		fontSize: Math.max(0.001, number(cells, 'Size', 10 / 72, report)),
		color: color(cells, 'Color', '#000000', resources, report),
		...(transparency > 0 ? { opacity: 1 - Math.round(transparency * 255) / 255 } : {}),
		bold: !!(bits & 1),
		italic: !!(bits & 2),
		underline: !!(bits & 4),
		strikethrough: number(cells, 'Strikethru', 0, report) !== 0,
		...characterExtras(cells, report),
	};
}
export function shapeText(
	sheet: Sheet,
	node: Element | undefined,
	width: number,
	height: number,
	resources: Resources,
	report: Report,
	consume: (length: number) => void,
	consumeParagraph: () => void,
	allowFieldEditing = false,
	master?: Element,
	ownFields?: ReadonlySet<string>,
): VisioText {
	const editableFields = editableTextFieldIndices(node, allowFieldEditing);
	const cells = sheet.cells;
	const characters = new Map(sectionRows(sheet, 'Character').map((row) => [row.index, row.cells]));
	const defaultCells =
		characters.get('0') ?? new Map<string, { value?: string; formula?: string }>();
	let currentCells = defaultCells;
	const runs: VisioTextRun[] = [];
	const paragraphMarkers: ParagraphMarker[] = [];
	const tabMarkers: ParagraphMarker[] = [];
	const fields: VisioTextField[] = [];
	let textOffset = 0,
		terminalDirectText = false;
	const used = new Set<Cells>();
	const asianBullet = sectionRows(sheet, 'Paragraph').some((row) =>
		eastAsian(measuredBullet(row.cells.get('BulletStr')?.value ?? '')),
	);
	const append = (text: string, direct = false, pageName = false) => {
		terminalDirectText = direct;
		if (text) {
			if (
				currentCells !== defaultCells &&
				!currentCells.has('FontScale') &&
				!used.has(currentCells)
			)
				reportIncompleteRow(report);
			used.add(currentCells);
			consume(text.length);
			// A page name can become another page's (`background-fields.ts`), with other letters.
			const asian =
				pageName || asianBullet || eastAsian(text)
					? literalFont(currentCells.get('AsianFont')?.value, resources)
					: undefined;
			runs.push({
				text,
				...runStyle(currentCells, resources, report, cells),
				...(asian ? { asianFontFamily: asian } : {}),
			});
			textOffset += text.length;
		}
	};
	const mark = (kind: TextRowMarker, index: string) => {
		if (kind === 'cp') currentCells = characters.get(index) ?? defaultCells;
		else (kind === 'pp' ? paragraphMarkers : tabMarkers).push({ offset: textOffset, index });
	};
	if (node) {
		const own = node !== master;
		for (const part of textRowParts(node, own ? master : undefined, resources.masterTextRows)) {
			if (typeof part === 'string') {
				if (part) append(part, true);
			} else if ('marker' in part) mark(part.marker, part.index);
			else if (part.nodeType === 3 || part.nodeType === 4) {
				if (part.nodeValue) append(part.nodeValue, true);
			} else if (part.nodeType === 1) {
				const element = part as Element;
				const kind = element.localName;
				if (kind === 'cp' || kind === 'tp' || kind === 'pp')
					mark(kind, element.getAttribute('IX') ?? '0');
				else if (kind === 'fld') {
					const field = textFieldDisplay(
						element,
						sheet,
						resources.fieldContext,
						currentCells.get('LangID')?.value,
						!own,
						!!ownFields?.has(element.getAttribute('IX') ?? '0'),
					);
					fields.push({
						start: textOffset,
						end: textOffset + field.text.length,
						cached: field.cached,
						...(field.index !== undefined && editableFields.has(field.index)
							? { editable: true }
							: {}),
						...(field.formula ? { formula: field.formula } : {}),
						...(field.index === undefined
							? {}
							: { index: field.index, format: field.format!, sourceKey: field.sourceKey! }),
					});
					append(field.text, false, PAGE_NAME.test(field.formula ?? ''));
				} else {
					report('unsupported-text-element', `Text element ${kind} is represented as plain text.`);
					append(element.textContent ?? '');
				}
			}
		}
	}
	const paragraph = sectionRows(sheet, 'Paragraph')[0]?.cells ?? new Map();
	const alignment = number(paragraph, 'HorzAlign', 1, report);
	// A size can be negative, for a shape measured from another one. The pins are then calculated with
	// the sign, but the text has the room of the absolute size, to the right and up (`negative-size-native.md`).
	const signedWidth = number(cells, 'Width', width, report),
		signedHeight = number(cells, 'Height', height, report);
	const textWidth = number(cells, 'TxtWidth', signedWidth, report),
		textHeight = number(cells, 'TxtHeight', signedHeight, report);
	const vertical = number(cells, 'VerticalAlign', 1, report);
	const storedText = runs.map((r) => r.text).join('');
	const defaultRun = runStyle(defaultCells, resources, report, cells);
	const paragraphs = textParagraphs(
		storedText,
		paragraphMarkers,
		sheet,
		defaultRun.fontFamily,
		defaultRun.fontSize,
		resources,
		report,
		runs,
		consumeParagraph,
		tabMarkers,
	);
	// Paragraph offsets use the stored final marker; logical runs exclude it.
	// A field's cached text is content, never a structural paragraph terminator.
	const lastRun = runs.at(-1);
	if (terminalDirectText && lastRun) lastRun.text = decodeVisioPlainText(lastRun.text);
	const plainText = runs.map((run) => run.text).join('');
	const decoration = new Map(
		sectionRows(sheet, 'User').map((row) => [
			row.name?.toLowerCase(),
			row.cells.get('Value')?.value,
		]),
	);
	const outline = decoration.get('ooxmltextoutline');
	const tabSpacing = number(cells, 'DefaultTabStop', VISIO_DEFAULT_TAB_SPACING, report);
	const result: VisioText = {
		plainText,
		...(number(cells, 'HideText', 0, report) ? { hidden: true } : {}),
		...(outline && /^#[0-9a-f]{6}$/i.test(outline) ? { outline } : {}),
		...(decoration.get('ooxmltextshadow') === '1' ? { shadow: true } : {}),
		...(decoration.get('ooxmltextglow') === '1' ? { glow: true } : {}),
		...textBackground(cells, resources, report),
		paragraphs,
		runs,
		...(fields.length ? { fields } : {}),
		...runStyle(defaultCells, resources, report, cells),
		horizontalAlign:
			alignment === 1 ? 'center' : alignment === 2 ? 'right' : alignment === 3 ? 'justify' : 'left',
		verticalAlign: vertical === 0 ? 'top' : vertical === 2 ? 'bottom' : 'middle',
		...(number(cells, 'TextDirection', 0, report) === 1 ? { vertical: true } : {}),
		width: Math.abs(textWidth),
		height: Math.abs(textHeight),
		transform: transform(
			number(cells, 'TxtPinX', signedWidth / 2, report),
			number(cells, 'TxtPinY', signedHeight / 2, report),
			number(cells, 'TxtLocPinX', textWidth / 2, report),
			number(cells, 'TxtLocPinY', textHeight / 2, report),
			number(cells, 'TxtAngle', 0, report),
		),
		margins: {
			left: number(cells, 'LeftMargin', 0, report),
			right: number(cells, 'RightMargin', 0, report),
			top: number(cells, 'TopMargin', 0, report),
			bottom: number(cells, 'BottomMargin', 0, report),
		},
		...(tabSpacing !== VISIO_DEFAULT_TAB_SPACING ? { defaultTabStop: tabSpacing } : {}),
	};
	if ([defaultCells, ...used].some((item) => fontOf(item, resources, cells).assumed))
		assumedFonts.add(result);
	return result;
}
