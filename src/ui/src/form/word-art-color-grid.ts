// The theme and standard colours of a WordArt fill or gradient stop, for the WordArt dialog and
// Excel's Text Fill, and of an icon's Graphics Fill. A theme swatch gives the theme colour itself, so it follows a later theme.
import {
	OFFICE_STANDARD_COLORS,
	themePaletteVariantLuminance,
	type ThemePaletteVariant,
} from 'ooxml-core/color';
import type { DrawingColor, DrawingColorTheme } from 'ooxml-core/drawingml';
import { wordArtColors, wordArtSrgb } from 'ooxml-core/drawingml/word-art-edit';
import { defineColorGrid, type OfficeColorPickEvent, type OfficeUiColorGrid } from '../controls';
import { wordArtEditText, type WordArtEditString } from './word-art-edit-strings';

/** The grid's ten columns as DrawingML scheme names. */
const COLUMNS = [
	'bg1',
	'tx1',
	'bg2',
	'tx2',
	'accent1',
	'accent2',
	'accent3',
	'accent4',
	'accent5',
	'accent6',
];
const STANDARD: readonly WordArtEditString[] = [
	'darkRed',
	'red',
	'orange',
	'yellow',
	'lightGreen',
	'green',
	'lightBlue',
	'blue',
	'darkBlue',
	'purple',
];

function themeColor(column: number, variant: ThemePaletteVariant | undefined): DrawingColor {
	const transforms: DrawingColor['transforms'] = [];
	if (variant) {
		const { lumMod, lumOff } = themePaletteVariantLuminance(variant);
		transforms.push({ name: 'lumMod', value: String(Math.round(lumMod * 100000)) });
		if (lumOff !== undefined)
			transforms.push({ name: 'lumOff', value: String(Math.round(lumOff * 100000)) });
	}
	return { kind: 'scheme', value: COLUMNS[column] ?? 'tx1', transforms };
}

export interface WordArtColorGridOptions {
	locale: string;
	/** The document's theme, so theme swatches show their real colours. */
	theme?: DrawingColorTheme | undefined;
	onPick(color: DrawingColor): void;
}

export interface WordArtColorGrid {
	element: HTMLElement;
	/** `RRGGBB` of a colour in the document's theme. */
	rgb(color: DrawingColor): string;
	hexOf(color: DrawingColor): string;
	/** Marks `color` (none when there is none yet) in the grid, which is named for what it colours. */
	update(color: DrawingColor | undefined, name: 'fill' | 'color'): void;
}

export function createWordArtColorGrid(
	doc: Document,
	options: WordArtColorGridOptions,
): WordArtColorGrid {
	const t = (key: WordArtEditString, values?: Record<string, string | number>) =>
		wordArtEditText(options.locale, key, values);
	const rgb = wordArtColors(options.theme);
	const hexOf = (color: DrawingColor) => `#${rgb(color).toLowerCase()}`;
	let shown = wordArtSrgb('000000');
	defineColorGrid(doc.defaultView?.customElements);
	const grid = doc.createElement('office-ui-color-grid') as OfficeUiColorGrid;
	grid.themeColors = COLUMNS.map((name) => hexOf({ kind: 'scheme', value: name, transforms: [] }));
	grid.themeNames = COLUMNS.map((name, index) =>
		name.startsWith('accent')
			? t('accent', { n: index - 3 })
			: t(name.startsWith('bg') ? 'background' : 'text', { n: name.slice(2) }),
	);
	grid.variantLabel = (column, variant) => t(variant.kind, { c: column, p: variant.percent });
	grid.standardColors = OFFICE_STANDARD_COLORS.map((swatch, index) => ({
		...swatch,
		label: STANDARD[index] ? t(STANDARD[index]) : swatch.label,
	}));
	grid.themeHeading = t('theme');
	grid.standardHeading = t('standard');
	grid.moreLabel = t('more');
	const custom = doc.createElement('input');
	custom.type = 'color';
	custom.hidden = true;
	const element = doc.createElement('div');
	element.append(grid, custom);

	grid.addEventListener('office-color-pick', (event) => {
		const { color, theme } = (event as OfficeColorPickEvent).detail;
		if (theme) options.onPick(themeColor(theme.column, theme.variant));
		else if (/^#[0-9a-f]{6}$/i.test(color))
			options.onPick(wordArtSrgb(color.slice(1).toUpperCase()));
	});
	grid.addEventListener('office-color-more', () => {
		custom.value = hexOf(shown);
		custom.click();
	});
	custom.addEventListener('change', () =>
		options.onPick(wordArtSrgb(custom.value.slice(1).toUpperCase())),
	);

	return {
		element,
		rgb,
		hexOf,
		update(color, name) {
			if (color) shown = color;
			grid.label = t(name);
			custom.setAttribute('aria-label', t(name));
			const theme = color?.kind === 'scheme' ? COLUMNS.indexOf(color.value) : -1;
			grid.selectedTheme = theme >= 0 && !color?.transforms.length ? { column: theme } : null;
			grid.value = color ? hexOf(color) : null;
		},
	};
}
