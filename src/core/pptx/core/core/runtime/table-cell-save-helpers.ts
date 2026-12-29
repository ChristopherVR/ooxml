import { cellColorOpacity } from '../../utils/table-cell-opacity';
import { themeColorRefToSolidFill, themeColorRefToXml } from '../../color/theme-color-ref';
import type { PptxTableCellParagraph, PptxTableCellStyle, XmlObject } from '../../types';
import {
	buildSrgbColorChoice,
	colorsEqual,
	serializeColorChoiceWithRef,
} from '../../utils/color-xml-preservation';
import { refWithStopOpacity } from '../builders/gradient-stop-opacity-xml';
import { canonicalJson } from './table-style-xml-helpers';
import { ensureXmlChildOrCreate, ensureXmlChildren } from '../../utils/xml-access';

/**
 * Optional callback to resolve a preserved colour-choice XML node back to a
 * hex string (so the writer can compare against the in-memory colour and
 * decide whether to re-emit the original or fall back to canonical srgb).
 */
export type ColorXmlResolver = (colorXml: XmlObject) => string | undefined;

type CellGradient = Pick<
	PptxTableCellStyle,
	| 'gradientFillStops'
	| 'gradientFillType'
	| 'gradientFillAngle'
	| 'gradientFillPathType'
	| 'gradientFillFocalPoint'
	| 'gradientFillFillToRect'
	| 'gradientFillTileRect'
>;

/** A cell's gradient as it is compared: a theme colour is its reference, in any theme. */
const gradientKey = (gradient: CellGradient): string => {
	const type = gradient.gradientFillType ?? 'linear';
	return canonicalJson([
		gradient.gradientFillStops?.map(({ color, position, opacity, colorRef }) => [
			colorRef ?? color?.toLowerCase(),
			position,
			opacity,
		]),
		type,
		type === 'linear'
			? (gradient.gradientFillAngle ?? 90)
			: [
					gradient.gradientFillPathType ?? 'circle',
					gradient.gradientFillFillToRect ?? gradient.gradientFillFocalPoint,
					gradient.gradientFillTileRect,
				],
	]);
};

/** Write fill mode (solid, gradient, pattern, none) into tcPr. */
export function writeCellFill(
	tcPr: XmlObject,
	style: PptxTableCellStyle,
	resolveColorXml?: ColorXmlResolver,
	readGradient?: (gradFill: XmlObject) => CellGradient,
): void {
	if (
		style.fillMode === 'gradient' &&
		style.gradientFillStops &&
		style.gradientFillStops.length > 0
	) {
		delete tcPr['a:solidFill'];
		delete tcPr['a:pattFill'];
		delete tcPr['a:blipFill'];
		delete tcPr['a:noFill'];
		// The model has no room for all of it (`@flip`, `a:lin/@scaled`).
		const authored = tcPr['a:gradFill'];
		if (authored && typeof authored === 'object' && !Array.isArray(authored) && readGradient) {
			if (gradientKey(readGradient(authored)) === gradientKey(style)) return;
		}
		const stops = style.gradientFillStops.map((stop) => {
			const posRaw = typeof stop.position === 'number' ? stop.position : 0;
			const position = Math.round(Math.max(0, Math.min(1, posRaw / 100)) * 100000);
			if (stop.colorRef) {
				return {
					'@_pos': String(position),
					'a:schemeClr': themeColorRefToXml(refWithStopOpacity(stop.colorRef, stop.opacity)),
				};
			}
			const original = stop.originalColorXml;
			if (
				original &&
				resolveColorXml?.(original)?.toLowerCase() === (stop.color || '').toLowerCase()
			) {
				return { '@_pos': String(position), ...original };
			}
			const stopXml: XmlObject = {
				'@_pos': String(position),
				'a:srgbClr': {
					'@_val': (stop.color || '000000').replace('#', ''),
				},
			};
			if (typeof stop.opacity === 'number') {
				(stopXml['a:srgbClr'] as XmlObject)['a:alpha'] = {
					'@_val': String(Math.round(Math.max(0, Math.min(1, stop.opacity)) * 100000)),
				};
			}
			return stopXml;
		});
		const gradientXml: XmlObject = { 'a:gsLst': { 'a:gs': stops } };
		const gradType = style.gradientFillType || 'linear';
		if (gradType === 'radial') {
			const pathType = style.gradientFillPathType || 'circle';
			const pathXml: XmlObject = { '@_path': pathType };
			if (style.gradientFillFillToRect) {
				const ftr = style.gradientFillFillToRect;
				pathXml['a:fillToRect'] = {
					'@_l': String(Math.round(ftr.l * 100000)),
					'@_t': String(Math.round(ftr.t * 100000)),
					'@_r': String(Math.round(ftr.r * 100000)),
					'@_b': String(Math.round(ftr.b * 100000)),
				};
			} else if (style.gradientFillFocalPoint) {
				const fp = style.gradientFillFocalPoint;
				pathXml['a:fillToRect'] = {
					'@_l': String(Math.round(fp.x * 100000)),
					'@_t': String(Math.round(fp.y * 100000)),
					'@_r': String(Math.round((1 - fp.x) * 100000)),
					'@_b': String(Math.round((1 - fp.y) * 100000)),
				};
			}
			gradientXml['a:path'] = pathXml;
			if (style.gradientFillTileRect) {
				const { l, t, r, b } = style.gradientFillTileRect;
				gradientXml['a:tileRect'] = Object.fromEntries(
					Object.entries({ l, t, r, b })
						.filter(([, value]) => value !== 0)
						.map(([key, value]) => [`@_${key}`, String(Math.round(value * 100000))]),
				);
			}
		} else {
			const angle = typeof style.gradientFillAngle === 'number' ? style.gradientFillAngle : 90;
			gradientXml['a:lin'] = {
				'@_ang': String(Math.round(angle * 60000)),
				'@_scaled': '1',
			};
		}
		tcPr['a:gradFill'] = gradientXml;
	} else if (style.fillMode === 'pattern' && style.patternFillPreset) {
		delete tcPr['a:solidFill'];
		delete tcPr['a:gradFill'];
		delete tcPr['a:blipFill'];
		delete tcPr['a:noFill'];
		const pattXml: XmlObject = {
			'@_prst': style.patternFillPreset,
		};
		if (style.patternFillForeground) {
			pattXml['a:fgClr'] = patternColor(
				style.patternFillForeground,
				style.patternFillForegroundAlpha,
			);
		}
		if (style.patternFillBackground) {
			pattXml['a:bgClr'] = patternColor(
				style.patternFillBackground,
				style.patternFillBackgroundAlpha,
			);
		}
		tcPr['a:pattFill'] = pattXml;
	} else if (style.fillMode === 'none') {
		delete tcPr['a:solidFill'];
		delete tcPr['a:gradFill'];
		delete tcPr['a:pattFill'];
		delete tcPr['a:blipFill'];
		// An explicit `a:noFill` (what the parser reads as 'none'): without it
		// the cell shows its table style's fill instead of none.
		tcPr['a:noFill'] = tcPr['a:noFill'] ?? {};
	} else if (style.fillMode !== 'image' && style.backgroundColor) {
		// Guarded against `fillMode === 'image'`: an image-filled cell may
		// still carry a fallback `backgroundColor` (e.g. for renderers that
		// cannot display the image), and without this guard that fallback
		// colour would make this branch fire and write a spurious
		// `a:solidFill` alongside the still-untouched `a:blipFill`, producing
		// two mutually exclusive fill children in the same `a:tcPr` even
		// though the cell's fill was never edited.
		delete tcPr['a:gradFill'];
		delete tcPr['a:pattFill'];
		delete tcPr['a:blipFill'];
		delete tcPr['a:noFill'];
		const resolvedOriginal =
			style.backgroundColorXml && resolveColorXml
				? resolveColorXml(style.backgroundColorXml)
				: undefined;
		tcPr['a:solidFill'] = serializeColorChoiceWithRef(
			style.backgroundColorRef,
			style.backgroundColorXml,
			resolvedOriginal,
			style.backgroundColor,
		);
	}
}

function patternColor(color: string, alpha: PptxTableCellStyle['backgroundAlpha']): XmlObject {
	const opacity = cellColorOpacity(color, alpha);
	return {
		'a:srgbClr': {
			'@_val': color.replace('#', ''),
			...(opacity !== undefined && {
				'a:alpha': { '@_val': String(Math.round(opacity * 100_000)) },
			}),
		},
	};
}

/** Whether the cell reader takes a width or a colour from a diagonal line. */
function isReadDiagonal(line: XmlObject): boolean {
	return parseInt(String(line['@_w'] ?? '0'), 10) > 0 || line['a:solidFill'] !== undefined;
}

/** Write diagonal border lines, keeping unchanged sRGB paint and its transforms. */
export function writeDiagonalBorders(
	tcPr: XmlObject,
	style: PptxTableCellStyle,
	emuPerPx: number,
	resolveColorXml?: ColorXmlResolver,
): void {
	const write = (tag: string, width: number | undefined, color: string | undefined): void => {
		if (width === undefined && color === undefined) {
			// The reader took a width or a colour from this line, so the style losing both
			// means the diagonal was removed (Table Design > Borders > No Border).
			const existing = tcPr[tag];
			if (existing && typeof existing === 'object' && isReadDiagonal(existing as XmlObject)) {
				delete tcPr[tag];
			}
			return;
		}
		const line = ensureXmlChildOrCreate(tcPr, tag);
		if (width !== undefined) {
			line['@_w'] = String(Math.round(width * emuPerPx));
		}
		const fill = line['a:solidFill'] as XmlObject | undefined;
		// Compare only theme-independent paint. A deck-level resolver can give a scheme
		// colour a different RGB than the slide/layout it was authored on.
		const originalRgb = fill?.['a:srgbClr'] === undefined ? undefined : resolveColorXml?.(fill);
		if (color && !colorsEqual(originalRgb, color)) {
			line['a:solidFill'] = buildSrgbColorChoice(color);
		}
	};

	write('a:lnTlToBr', style.borderDiagDownWidth, style.borderDiagDownColor);
	write('a:lnBlToTr', style.borderDiagUpWidth, style.borderDiagUpColor);
}

/**
 * Write the size an empty paragraph is drawn at into its `a:endParaRPr`: the
 * paragraph's own `endParaFontSize`, else, in a cell with no text at all, the
 * cell's `fontSize`. Without it an empty cell reopens at the deck's default
 * size and its row grows (#39). An empty line between text lines keeps its
 * markup unless its size was given, so an unedited deck is not restyled.
 */
function writeEmptyParagraphSizes(
	xmlCell: XmlObject,
	style: PptxTableCellStyle,
	paragraphs: readonly PptxTableCellParagraph[] | undefined,
	ensureArray: (val: unknown) => XmlObject[],
): void {
	const txBody = xmlCell['a:txBody'];
	if (!txBody || typeof txBody !== 'object') {
		return;
	}
	const xmlParagraphs = ensureXmlChildren(txBody as XmlObject, 'a:p');
	const empty = xmlParagraphs.map((paragraph) =>
		['a:r', 'a:fld', 'a:br'].every((tag) => ensureArray(paragraph[tag]).length === 0),
	);
	const cellFallback = empty.every(Boolean) ? style.fontSize : undefined;
	for (const [index, paragraph] of xmlParagraphs.entries()) {
		const size = paragraphs?.[index]?.endParaFontSize ?? cellFallback;
		if (!empty[index] || size === undefined) {
			continue;
		}
		// CT_TextParagraph ends with `endParaRPr`, and an empty paragraph has
		// at most `a:pPr` before it, so a created node is appended.
		const endParaRPr = ensureXmlChildOrCreate(paragraph, 'a:endParaRPr', 'last');
		endParaRPr['@_sz'] = String(Math.round(size * 100));
	}
}

/**
 * Write font properties into all runs across all paragraphs, and the size of
 * each empty paragraph into its `a:endParaRPr`.
 */
export function writeCellTextFormatting(
	xmlCell: XmlObject,
	style: PptxTableCellStyle,
	ensureArray: (val: unknown) => XmlObject[],
	cellParagraphs?: readonly PptxTableCellParagraph[],
): void {
	writeEmptyParagraphSizes(xmlCell, style, cellParagraphs, ensureArray);
	if (
		style.bold === undefined &&
		style.italic === undefined &&
		style.underline === undefined &&
		style.fontSize === undefined &&
		style.color === undefined
	) {
		return;
	}

	const paragraphs = ensureArray(
		(xmlCell['a:txBody'] as XmlObject | undefined)?.['a:p'],
	) as XmlObject[];
	for (const paragraph of paragraphs) {
		const runs = ensureArray(paragraph?.['a:r']);
		const rebuiltRuns: XmlObject[] = [];
		let runsChanged = false;
		for (const run of runs) {
			if (!run) {
				rebuiltRuns.push(run);
				continue;
			}
			// OOXML CT_RegularTextRun schema order is `rPr?, t`. fast-xml-parser
			// emits keys in insertion order, so if the run already has `a:t`
			// but no `a:rPr`, simply assigning `run['a:rPr'] = {}` appends it
			// *after* `a:t` and produces schema-invalid output. Rebuild the
			// run object so `a:rPr` is always the first key.
			const existingRPr = (run['a:rPr'] as XmlObject | undefined) ?? {};
			const rPr: XmlObject = { ...existingRPr };
			if (style.bold !== undefined) {
				rPr['@_b'] = style.bold ? '1' : '0';
			}
			if (style.italic !== undefined) {
				rPr['@_i'] = style.italic ? '1' : '0';
			}
			if (style.underline !== undefined) {
				rPr['@_u'] = style.underline ? 'sng' : 'none';
			}
			if (style.fontSize !== undefined) {
				rPr['@_sz'] = String(Math.round(style.fontSize * 100));
			}
			if (style.color) {
				rPr['a:solidFill'] = style.colorRef
					? themeColorRefToSolidFill(style.colorRef)
					: { 'a:srgbClr': { '@_val': style.color.replace('#', '') } };
			}
			// Preserve every other run child (a:t, a:rtl, etc.) in its
			// original relative order, but force a:rPr to come first.
			const rebuilt: XmlObject = { 'a:rPr': rPr };
			for (const key of Object.keys(run)) {
				if (key === 'a:rPr') {
					continue;
				}
				rebuilt[key] = run[key];
			}
			rebuiltRuns.push(rebuilt);
			runsChanged = true;
		}
		if (runsChanged && rebuiltRuns.length > 0) {
			paragraph['a:r'] = rebuiltRuns.length === 1 ? rebuiltRuns[0] : rebuiltRuns;
		}
	}
}
