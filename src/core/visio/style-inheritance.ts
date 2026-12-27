import { VisioPackageError } from './package';
import {
	attribute,
	emptySheet,
	mergeSheets,
	number,
	type Cells,
	type Report,
	type Sheet,
} from './sheet';

export interface StyleRecord {
	sheet: Sheet;
	attributes: Map<string, string>;
}
export interface StyleContext {
	styles: Map<string, StyleRecord>;
	styleCache: Map<string, Sheet>;
	report: Report;
	checkTime: () => void;
}
export function styleSheet(
	id: string,
	category: string,
	context: StyleContext,
	visited = new Set<string>(),
): Sheet {
	context.checkTime();
	const key = `${category}:${id}`;
	const cached = context.styleCache.get(key);
	if (cached) return cached;
	if (visited.has(key)) {
		context.report('style-inheritance-cycle', `Style ${id} has cyclic inheritance.`);
		return emptySheet();
	}
	const style = context.styles.get(id);
	if (!style) {
		context.report('missing-style', `Style ${id} could not be resolved.`);
		return emptySheet();
	}
	const enabledCell =
		category === 'LineStyle'
			? 'EnableLineProps'
			: category === 'FillStyle'
				? 'EnableFillProps'
				: 'EnableTextProps';
	if (visited.size > 64)
		throw new VisioPackageError('STYLE_DEPTH_LIMIT', 'Style inheritance depth limit exceeded.');
	visited.add(key);
	const parent = style.attributes.get(category);
	const inherited =
		parent !== undefined && parent !== id
			? styleSheet(parent, category, context, visited)
			: emptySheet();
	// Visio 16 looks through a style that does not have the category, to the one it is based on.
	if (number(style.sheet.cells, enabledCell, 1, context.report) === 0) {
		context.styleCache.set(key, inherited);
		return inherited;
	}
	const full = mergeSheets(inherited, style.sheet);
	// Visio 16 takes the theme and Quick Style selectors from the FillStyle alone, those of the line
	// and the text included (`theme-paint-native.md`).
	const pattern =
		category === 'LineStyle'
			? /^(Line|BeginArrow|EndArrow|Rounding|Lock(Width|Height|Aspect)$)/
			: category === 'FillStyle'
				? /^(Fill|Shdw|ShapeShdw|QuickStyle|(Color|Effect|Connector|Font)SchemeIndex$|(Theme|VariationColor|VariationStyle)Index$|RotateGradientWithShape|UseGroupGradient|Glow|SoftEdges|Reflection|Bevel|Lock(Width|Height|Aspect)$)/
				: /^(LeftMargin|RightMargin|TopMargin|BottomMargin|VerticalAlign|TextBkgnd|TextBkgndTrans|Lock(Width|Height|Aspect))$/;
	const result = {
		cells: new Map([...full.cells].filter(([key]) => pattern.test(key))),
		sections: new Map(
			[...full.sections].filter(
				([, section]) =>
					(category === 'TextStyle' && ['Character', 'Paragraph', 'Tabs'].includes(section.name)) ||
					(category === 'FillStyle' && section.name === 'FillGradient') ||
					(category === 'LineStyle' && section.name === 'LineGradient'),
			),
		),
	};
	context.styleCache.set(key, result);
	return result;
}

const THEME_SELECTOR =
	/^(ColorSchemeIndex|EffectSchemeIndex|ConnectorSchemeIndex|FontSchemeIndex|VariationColorIndex|VariationStyleIndex)$/;
/** The cells of a page, whose theme selectors also come from the styles its sheet names. */
export function pageThemeCells(
	pageSheet: Element | undefined,
	own: Cells,
	context: StyleContext,
): Cells {
	const cells: Cells = new Map();
	for (const category of ['LineStyle', 'FillStyle', 'TextStyle']) {
		const id = attribute(pageSheet, category);
		if (id === undefined) continue;
		for (const [name, cell] of styleSheet(id, category, context).cells)
			if (THEME_SELECTOR.test(name)) cells.set(name, cell);
	}
	return new Map([...cells, ...own]);
}
