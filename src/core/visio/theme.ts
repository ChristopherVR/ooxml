/**
 * Original bounded implementation from MS-VSDX 2.2.7.4.1 and 2.2.7.4.5:
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/cd5bb66b-7f2f-49b5-a630-9ae976bbdb26
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/79aed9f8-5d10-4038-9106-7d1927fa0575
 * Only color-bearing quick-style properties are represented here.
 */
import { parseThemeColorScheme, parseThemeFontScheme, type DrawingColor } from '../drawingml/index';
import type { VisioPackage } from './package';
import { yes, type Report } from './sheet';
import {
	DRAWING_NS,
	extension,
	integer,
	parsedColorChoice,
	themeChild,
	themeChildren,
	THEME_NS,
} from './theme-color';

export interface VisioTheme {
	/** `a:theme/@name`, when present. */
	name?: string;
	/** Package path of the theme part. */
	part?: string;
	colorId: number | undefined;
	/** Of a colour scheme made by the user (ID 65535): the unique ID of its hidden master. */
	colorGuid?: string;
	/** The font scheme ID (`a:fontScheme` extension), when the part has one. */
	fontId?: number;
	/** The theme's heading (major) and body (minor) Latin typefaces, when named. */
	majorFont?: string;
	minorFont?: string;
	effectId: number | undefined;
	/** The theme as a whole, which the style variants belong to. */
	themeId: number | undefined;
	connectorId: number | undefined;
	/** Scheme slots (`dk1`, `lt1`, `accent1`-`accent6`) and the Visio `bkgnd` extension colour. */
	colors: Map<string, DrawingColor>;
	/** Visio variation colours `varColor1`-`varColor7`, keyed `1`-`7`. */
	variants: Map<string, DrawingColor>[];
	/** Whether a variant shows its first colour for all of 100-106; 200-206 still tell them apart. */
	monotone: boolean[];
	variationStyles: Element[][];
	fills: Element[];
	lines: Element[];
	fonts: Element[];
	effects: Element[];
	connectorFills: Element[];
	connectorLines: Element[];
	connectorFonts: Element[];
	connectorEffects: Element[];
	/** FillPattern of each fill format (`vt:fillProps`), whatever the kind of the fill. */
	fillPatterns: number[];
	/** What `vt:lineEx` adds to the line formats, by matrix: the first entry is for matrix 0. */
	lineStyles: ThemeLineStyle[];
	connectorLineStyles: ThemeLineStyle[];
}
export interface ThemeLineStyle {
	pattern: number;
	/** Corner radius in EMU. */
	rounding: number;
	arrows: { begin: number; beginSize: number; end: number; endSize: number };
}
const VISIO_SCHEME_SLOTS = [
	'dk1',
	'lt1',
	'accent1',
	'accent2',
	'accent3',
	'accent4',
	'accent5',
	'accent6',
] as const;
const componentId = (node: Element | undefined) =>
	integer(themeChild(node, 'schemeID', THEME_NS)?.getAttribute('schemeEnum'));
/** Read only bounded, internal DrawingML theme parts using the existing package limits. */
export async function loadVisioThemes(
	pkg: VisioPackage,
	source: string,
	report: Report,
): Promise<VisioTheme[]> {
	const result: VisioTheme[] = [];
	for (const rel of (await pkg.relationships(source)).values()) {
		if (
			rel.type !== 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme' ||
			rel.mode === 'External'
		)
			continue;
		const root = await pkg.readXml(rel.target, 'theme');
		if (root.namespaceURI !== DRAWING_NS) {
			report('unsupported-theme', 'A theme uses an unsupported XML namespace.', {
				part: rel.target,
			});
			continue;
		}
		const base = themeChild(root, 'themeElements');
		const palette = themeChild(base, 'clrScheme');
		// The shared reader parses the scheme; Visio keeps only slots holding exactly one `a:` colour.
		const scheme = parseThemeColorScheme(themeChild(base ?? root, 'clrScheme')).colors;
		const colors = new Map<string, DrawingColor>();
		for (const name of VISIO_SCHEME_SLOTS) {
			const color = scheme[name];
			if (color && parsedColorChoice(themeChild(palette, name))) colors.set(name, color);
		}
		const background = parsedColorChoice(extension(palette, 'bkgnd'));
		if (background) colors.set('bkgnd', background);
		const variantNodes = themeChildren(
			extension(palette, 'variationClrSchemeLst'),
			'variationClrScheme',
			THEME_NS,
		).slice(0, 4);
		const variants = variantNodes.map((variant) => {
			const entries = new Map<string, DrawingColor>();
			for (let index = 1; index <= 7; index++) {
				const choice = parsedColorChoice(themeChild(variant, `varColor${index}`, THEME_NS));
				if (choice) entries.set(String(index), choice);
			}
			return entries;
		});
		const format = themeChild(base, 'fmtScheme');
		const connector = extension(base, 'fmtConnectorScheme');
		const fonts = extension(base, 'fontStylesGroup');
		const lineStyles = extension(base, 'lineStyles');
		const name = root.getAttribute('name');
		const fontScheme = parseThemeFontScheme(themeChild(base ?? root, 'fontScheme'));
		const fontId = integer(
			extension(themeChild(base, 'fontScheme'), 'schemeID')?.getAttribute('schemeEnum'),
		);
		const face = (value: string | undefined) =>
			value && value.length <= 256 && !/[\u0000-\u001f\u007f]/.test(value) ? value : undefined;
		const major = face(fontScheme.major.latin);
		const minor = face(fontScheme.minor.latin);
		const colorScheme = extension(palette, 'schemeID');
		const colorId = integer(colorScheme?.getAttribute('schemeEnum'));
		const colorGuid = colorId === 65535 && colorScheme!.getAttribute('schemeGUID');
		result.push({
			...(name ? { name: name.slice(0, 256) } : {}),
			part: rel.target,
			...(fontId === undefined ? {} : { fontId }),
			...(major ? { majorFont: major } : {}),
			...(minor ? { minorFont: minor } : {}),
			colorId,
			...(colorGuid ? { colorGuid: colorGuid.toUpperCase() } : {}),
			themeId: componentId(extension(base, 'themeScheme')),
			effectId: componentId(extension(base, 'fmtSchemeEx')),
			connectorId: componentId(extension(base, 'fmtConnectorSchemeEx')),
			colors,
			variants,
			monotone: variantNodes.map((node) => yes(node.getAttribute('monotone') ?? undefined)),
			variationStyles: themeChildren(
				extension(base, 'variationStyleSchemeLst'),
				'variationStyleScheme',
				THEME_NS,
			)
				.slice(0, 4)
				.map((variant) => themeChildren(variant, 'varStyle', THEME_NS).slice(0, 4)),
			fills: formatList(format, 'fillStyleLst'),
			effects: themeChildren(themeChild(format, 'effectStyleLst'), 'effectStyle').slice(0, 6),
			lines: themeChildren(themeChild(format, 'lnStyleLst'), 'ln').slice(0, 6),
			fonts: themeChildren(themeChild(fonts, 'fontStyles', THEME_NS), 'fontProps', THEME_NS).slice(
				0,
				6,
			),
			connectorFills: formatList(connector, 'fillStyleLst'),
			connectorEffects: themeChildren(themeChild(connector, 'effectStyleLst'), 'effectStyle').slice(
				0,
				6,
			),
			connectorLines: themeChildren(themeChild(connector, 'lnStyleLst'), 'ln').slice(0, 6),
			connectorFonts: themeChildren(
				themeChild(fonts, 'connectorFontStyles', THEME_NS),
				'fontProps',
				THEME_NS,
			).slice(0, 6),
			fillPatterns: themeChildren(extension(base, 'fillStyles'), 'fillProps', THEME_NS)
				.slice(0, 6)
				.map((props) => integer(props.getAttribute('pattern')) ?? 1),
			lineStyles: lineStyleList(lineStyles, 'fmtSchemeLineStyles'),
			connectorLineStyles: lineStyleList(lineStyles, 'fmtConnectorSchemeLineStyles'),
		});
	}
	return result;
}
function lineStyleList(parent: Element | undefined, name: string): ThemeLineStyle[] {
	return themeChildren(themeChild(parent, name, THEME_NS), 'lineStyle', THEME_NS)
		.slice(0, 7)
		.map((style) => {
			const more = themeChild(style, 'lineEx', THEME_NS);
			const read = (key: string, fallback: number) => integer(more?.getAttribute(key)) ?? fallback;
			return {
				pattern: read('pattern', 1),
				rounding: read('rndg', 0),
				arrows: {
					begin: read('start', 0),
					beginSize: read('startSize', 2),
					end: read('end', 0),
					endSize: read('endSize', 2),
				},
			};
		});
}
function formatList(parent: Element | undefined, name: string): Element[] {
	const list = themeChild(parent, name);
	return list
		? Array.from(list.childNodes)
				.filter(
					(node): node is Element =>
						node.nodeType === 1 && (node as Element).namespaceURI === DRAWING_NS,
				)
				.slice(0, 6)
		: [];
}
