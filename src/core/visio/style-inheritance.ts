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
export type StyleCategory = 'LineStyle' | 'FillStyle' | 'TextStyle';
export const STYLE_CATEGORIES: readonly StyleCategory[] = ['LineStyle', 'FillStyle', 'TextStyle'];
/**
 * The cells a shape takes from each of its styles. Every cell a style can hold was tried in Visio 16
 * (`instance-style-native.md`). The fill style brings all but the line and the text: effects, 3-D and
 * the theme and Quick Style selectors, those of the line and the text included, and also the line
 * gradient, which the documentation gives to the line style.
 */
const STYLE_CELLS: Readonly<Record<StyleCategory, RegExp>> = {
	LineStyle:
		/^(?:Line(?:Weight|Color|ColorTrans|Pattern|Cap)|CompoundType|Rounding|(?:Begin|End)Arrow(?:Size)?)$/,
	FillStyle:
		/^(?:Fill|LineGradient|Shdw(?:Foregnd(?:Trans)?|Pattern)$|ShapeShdw|QuickStyle|(?:Color|Effect|Connector|Font)SchemeIndex$|(?:Theme|VariationColor|VariationStyle|Embellishment)Index$|RotateGradientWithShape|UseGroupGradient|Glow|SoftEdges|Reflection|Bevel|Sketch|Rotation|Perspective$|KeepTextFlat$|DistanceFromGround$)/,
	TextStyle:
		/^(?:(?:Left|Right|Top|Bottom)Margin|VerticalAlign|TextBkgnd(?:Trans)?|TextDirection|DefaultTabStop)$/,
};
const STYLE_SECTIONS: Readonly<Record<StyleCategory, readonly string[]>> = {
	LineStyle: [],
	FillStyle: ['FillGradient', 'LineGradient'],
	TextStyle: ['Character', 'Paragraph', 'Tabs'],
};
/**
 * The cells of no category: locks, behavior and picture settings. A shape takes them from its fill
 * style too, but only where neither it nor its master saves them. In Visio that goes for the routing
 * of connectors as well. Those cells are left out: a line that has them is read as a connector.
 */
const OTHER_CELLS = new RegExp(
	`^(?:${[
		'Lock\\w+|NonPrinting|Hide(?:Text|ForApply)|Display(?:Mode|Level)|SelectMode|LangID|LocalizeMerge',
		'Gamma|Contrast|Brightness|Sharpen|Blur|Denoise|Transparency|Comment|Calendar|ShapeKeywords',
		'No(?:AlignBox|CtlHandles|ObjHandles|Proofing)|Is(?:Drop|Snap|TextEdit)\\w+',
		'DontMoveChildren|DropOnPageScale|UpdateAlignBox',
	].join('|')})$`,
);

/**
 * What of its master an instance does not take. A style set on the instance itself replaces all the
 * master saves in that category, whatever the style of the master.
 */
export function replacedByStyle(has: (category: StyleCategory) => boolean) {
	const own = STYLE_CATEGORIES.filter(has);
	return (
		own.length > 0 && {
			cell: (name: string) => own.some((category) => STYLE_CELLS[category].test(name)),
			section: (name: string) => own.some((category) => STYLE_SECTIONS[category].includes(name)),
		}
	);
}

/** What an instance takes from its master, with the styles set on the instance (`replacedByStyle`). */
export function masterSheet(
	master: Sheet,
	attributes: ReadonlyMap<string, string>,
	styles: ReadonlyMap<string, StyleRecord>,
): Sheet {
	const replaced = replacedByStyle((category) => styles.has(attributes.get(category) ?? ''));
	if (!replaced) return master;
	return {
		cells: new Map([...master.cells].filter(([name]) => !replaced.cell(name))),
		sections: new Map([...master.sections].filter(([, { name }]) => !replaced.section(name))),
	};
}

/**
 * A style without the cells it only repeats from the one it is based on (`F="Inh"`). Visio takes those
 * from there, and the value saved beside them can be an old one (`inherited-style-values-native.md`).
 */
function followed(parent: Sheet, own: Sheet): Sheet {
	const rest = (cells: Cells, base: Cells | undefined): Cells =>
		new Map([...cells].filter(([name, cell]) => cell.formula !== 'Inh' || !base?.has(name)));
	return {
		cells: rest(own.cells, parent.cells),
		sections: new Map(
			[...own.sections].map(([key, section]) => {
				const base = parent.sections.get(key);
				const rows = new Map(
					[...section.rows].map(([index, row]) => [
						index,
						{ ...row, cells: rest(row.cells, base?.rows.get(index)?.cells) },
					]),
				);
				return [key, { ...section, cells: rest(section.cells, base?.cells), rows }];
			}),
		),
	};
}

export interface StyleContext {
	styles: Map<string, StyleRecord>;
	styleCache: Map<string, Sheet>;
	report: Report;
	checkTime: () => void;
}
export function styleSheet(
	id: string,
	category: StyleCategory,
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
	const full = mergeSheets(inherited, followed(inherited, style.sheet));
	const passed = (name: string) =>
		STYLE_CELLS[category].test(name) || (category === 'FillStyle' && OTHER_CELLS.test(name));
	const result = {
		cells: new Map([...full.cells].filter(([name]) => passed(name))),
		sections: new Map(
			[...full.sections].filter(([, section]) => STYLE_SECTIONS[category].includes(section.name)),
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
	for (const category of STYLE_CATEGORIES) {
		const id = attribute(pageSheet, category);
		if (id === undefined) continue;
		for (const [name, cell] of styleSheet(id, category, context).cells)
			if (THEME_SELECTOR.test(name)) cells.set(name, cell);
	}
	return new Map([...cells, ...own]);
}
