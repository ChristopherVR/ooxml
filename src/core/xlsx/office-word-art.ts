// WordArt made in Excel: a text box whose letters have an outline, a gradient, an effect or a
// transform, in any font and with parts the WordArt commands do not show. This reads how such text
// looks and what the commands show of it; `edit/office-word-art.ts` changes only what they changed.
import { parseDrawingFill, parseDrawingLine } from '../drawingml/drawing-fill';
import { resolveDrawingColor, type DrawingColorTheme } from '../drawingml/drawing-color';
import type { DrawingColor, DrawingFill } from '../drawingml/types';
import { readWordArtWarp, type WordArtStyle } from '../drawingml/word-art';
import {
	normalizeWordArtColor,
	wordArtGradientFrom,
	wordArtSolidFill,
	wordArtSrgb,
	type GradientPaintSource,
	type WordArtColors,
	type WordArtGradientPath,
} from '../drawingml/word-art-gradient';
import { officeThemeColor } from '../drawingml/word-art-office-color';
import { NS, elements, first, type XmlElement } from '../xml/index';
import type { OfficeWordArt, ShapeNode } from './model-shapes';
import { readDrawingEffectView } from './read/drawing-format';

/** The text runs, fields and breaks of a text body, in order. */
export const textRuns = (body: XmlElement | undefined): XmlElement[] =>
	(body ? elements(body) : [])
		.filter((node) => node.localName === 'p' && node.namespaceURI === NS.a)
		.flatMap((paragraph) => elements(paragraph))
		.filter((node) => node.namespaceURI === NS.a && /^(?:r|fld|br)$/.test(node.localName));

/** Whether the letters of a run are painted as WordArt is: more than a colour. */
function isStyled(props: XmlElement | undefined): boolean {
	const line = first(props, 'ln', NS.a);
	const effects = first(props, 'effectLst', NS.a);
	return (
		['noFill', 'gradFill', 'pattFill', 'blipFill'].some((name) => first(props, name, NS.a)) ||
		(!!line && elements(line).some((node) => /^(?:solid|grad|patt)Fill$/.test(node.localName))) ||
		(!!effects && elements(effects).length > 0)
	);
}

/**
 * How WordArt of Excel looks, from its first letters; nothing for other text. `color` is that of
 * text without one of its own in this shape.
 */
export function readOfficeWordArt(
	body: XmlElement | undefined,
	color?: DrawingColor,
): OfficeWordArt | undefined {
	const properties = first(body, 'bodyPr', NS.a);
	const runs = textRuns(body).filter((run) => first(run, 't', NS.a)?.textContent);
	if (!runs.length) return undefined;
	const propsOf = (run: XmlElement | undefined) => first(run, 'rPr', NS.a);
	const warp = readWordArtWarp(properties);
	if (
		!warp &&
		properties?.getAttribute('fromWordArt') !== '1' &&
		!runs.some((run) => isStyled(propsOf(run)))
	)
		return undefined;
	const props = propsOf(runs[0]);
	const fill = parseDrawingFill(props) ?? (color && { kind: 'solid', color });
	const { sourceXml: _xml, ...line } = parseDrawingLine(first(props, 'ln', NS.a)) ?? {};
	const effects = readDrawingEffectView(props)?.effects;
	const caps = props?.getAttribute('cap');
	return {
		...(fill && { fill }),
		...(line.fill && { line }),
		...(effects?.length && { effects }),
		...((caps === 'all' || caps === 'small') && { caps }),
		...(warp && { warp }),
	};
}

/** The colours of `theme` as `RRGGBB`, of every kind of DrawingML colour. */
const colorsOf =
	(theme?: DrawingColorTheme): WordArtColors =>
	(color) => {
		const scheme = (name: string) => theme?.scheme(name) ?? officeThemeColor(name);
		const hex = resolveDrawingColor(color, { ...theme, scheme })?.hex;
		return hex ? hex.slice(1).toUpperCase() : '000000';
	};

const alphaOf = ({ transforms }: DrawingColor) => transforms.filter(({ name }) => name === 'alpha');

/** The text fill as the WordArt commands know it. A colour they cannot hold is given as sRGB. */
function paintOf(fill: DrawingFill | undefined, rgb: WordArtColors): GradientPaintSource {
	const known = (color: DrawingColor) =>
		normalizeWordArtColor(color) ?? { ...wordArtSrgb(rgb(color)), transforms: alphaOf(color) };
	if (fill?.kind === 'solid') return wordArtSolidFill(known(fill.color), rgb);
	if (fill?.kind === 'gradient') {
		const stops = fill.stops.map(({ position, color }) => ({
			position: Math.round(position * 1000),
			color: known(color),
		}));
		const { l, t, r, b } = fill.fillToRect ?? { l: 0, t: 0, r: 0, b: 0 };
		const focus = [l, t, r, b].map((side) => Math.round(side * 100000));
		const along: WordArtGradientPath = fill.path
			? { path: fill.path as 'circle', ...(fill.fillToRect && { focus: focus as never }) }
			: {};
		const turn = fill.path ? 0 : (fill.angle ?? 0);
		const angle = Math.round(turn * 60000) % 21600000;
		const paint = wordArtGradientFrom(stops, angle, rgb, along);
		if (paint) return paint;
		if (stops[0]) return wordArtSolidFill(stops[0].color, rgb);
	}
	// Hollow letters are ones nothing shows of; text without a fill of its own is in the text colour.
	return fill?.kind === 'none'
		? {
				fill: 'FFFFFF',
				fillColor: { ...wordArtSrgb('FFFFFF'), transforms: [{ name: 'alpha', value: '0' }] },
			}
		: wordArtSolidFill({ kind: 'scheme', value: 'tx1', transforms: [] }, rgb);
}

/** What the WordArt commands show of `look`, its colours those of `theme`. */
export function officeWordArtStyle(look: OfficeWordArt, theme?: DrawingColorTheme): WordArtStyle {
	const rgb = colorsOf(theme);
	const { line, effects = [], warp } = look;
	const stroke =
		line?.fill?.kind === 'solid'
			? line.fill.color
			: line?.fill?.kind === 'gradient'
				? line.fill.stops[0]?.color
				: undefined;
	const style: WordArtStyle = { ...paintOf(look.fill, rgb) };
	if (stroke) style.outline = rgb(stroke);
	for (const effect of effects) {
		if ((effect.kind === 'outerShadow' || effect.kind === 'innerShadow') && effect.color)
			style.shadow ??= rgb(effect.color);
		if (effect.kind === 'glow' && effect.color && effect.radiusEmu) {
			const alpha = Number(alphaOf(effect.color).at(-1)?.value ?? 100000);
			style.glow = { color: rgb(effect.color), radiusEmu: effect.radiusEmu, opacity: alpha };
		}
		if (effect.kind === 'reflection')
			style.reflection = {
				blurRadiusEmu: effect.blurRadiusEmu ?? 0,
				distanceEmu: effect.distanceEmu ?? 0,
				startOpacity: effect.startAlpha ?? 100000,
				endOpacity: effect.endAlpha ?? 0,
				scaleY: effect.scaleY ?? 100000,
			};
	}
	if (warp) style.warp = warp;
	return style;
}

/** The WordArt of a shape as the commands start from it, in the colours of the workbook's theme. */
export const shapeWordArtStyle = (
	shape: ShapeNode,
	theme?: DrawingColorTheme,
): WordArtStyle | undefined =>
	shape.officeWordArt ? officeWordArtStyle(shape.officeWordArt, theme) : shape.wordArt;
