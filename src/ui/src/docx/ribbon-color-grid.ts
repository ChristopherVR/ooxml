import type { ThemeCatalog, ThemeColorReference } from 'ooxml-core/docx';
import { wordThemePickerPalette, wordThemePickerReference } from 'ooxml-core/docx/ui';
import { defineColorGrid } from '../controls-chrome';
import type { OfficeColorPick, OfficeUiColorGrid } from '../controls';
import { localeOf, translate } from './localization';
import { closeRibbonPopover, mountPopover } from './ribbon-popover';

/** Word's Office theme colours, in Word's column order, with their names. */
const THEME: Array<[string, string]> = [
	['#ffffff', 'White, Background 1'],
	['#000000', 'Black, Text 1'],
	['#e7e6e6', 'Light Gray, Background 2'],
	['#44546a', 'Blue-Gray, Text 2'],
	['#4472c4', 'Blue, Accent 1'],
	['#ed7d31', 'Orange, Accent 2'],
	['#a5a5a5', 'Gray, Accent 3'],
	['#ffc000', 'Gold, Accent 4'],
	['#5b9bd5', 'Blue, Accent 5'],
	['#70ad47', 'Green, Accent 6'],
];
const STANDARD: Array<[string, string]> = [
	['#c00000', 'Dark Red'],
	['#ff0000', 'Red'],
	['#ffc000', 'Orange'],
	['#ffff00', 'Yellow'],
	['#92d050', 'Light Green'],
	['#00b050', 'Green'],
	['#00b0f0', 'Light Blue'],
	['#0070c0', 'Blue'],
	['#002060', 'Dark Blue'],
	['#7030a0', 'Purple'],
];

/** Column names of a theme other than Office's, which Word names by slot. */
const SLOT_NAMES = [
	'design.light1',
	'design.dark1',
	'design.light2',
	'design.dark2',
	'design.accent1',
	'design.accent2',
	'design.accent3',
	'design.accent4',
	'design.accent5',
	'design.accent6',
] as const;

export interface ColorGridOptions {
	/** Label of the first row's "clear" command, or omitted when the property cannot be cleared. */
	noneLabel?: string;
	/** The document theme the Theme Colors row shows; asked of the editor when omitted. */
	theme?: ThemeCatalog | undefined;
}

/** A picked colour: `#rrggbb` or `'none'`, and for a Theme Colors swatch its theme reference. */
export type ColorGridChoice = (value: string, theme?: ThemeColorReference) => void;

/** Detail of `docx-document-theme`: the editor fills in its document theme. */
export interface DocumentThemeRequest {
	theme?: ThemeCatalog | undefined;
}

/** Asks the editor around `anchor` for its document theme (`docx-document-theme`). */
function documentTheme(anchor: HTMLElement): ThemeCatalog | undefined {
	const detail: DocumentThemeRequest = {};
	anchor.dispatchEvent(
		new CustomEvent('docx-document-theme', { bubbles: true, composed: true, detail }),
	);
	return detail.theme;
}

/**
 * Word's colour picker on the shared `office-ui-color-grid`: a no-colour row, Theme Colors (the
 * document theme's ten columns, each a colour over the five variants Word derives from it),
 * Standard Colors and More Colors (the browser's colour dialog). A choice is reported as
 * `#rrggbb`, or `'none'`; a Theme Colors swatch also reports the theme reference Word stores for
 * it, so the colour follows a later theme change.
 */
export function openColorGridPopover(
	anchor: HTMLElement,
	choose: ColorGridChoice,
	options: ColorGridOptions = {},
): void {
	const locale = localeOf(anchor);
	const say = (text: string) => translate(locale, text as never);
	defineColorGrid();
	const pop = document.createElement('div');
	pop.className = 'ribbon-popover color-grid';
	const pick = (value: string, theme?: ThemeColorReference) => {
		closeRibbonPopover();
		choose(value, theme);
	};
	const grid = document.createElement('office-ui-color-grid') as OfficeUiColorGrid;
	const palette = wordThemePickerPalette(options.theme ?? documentTheme(anchor));
	// The Office theme's columns keep Word's colour names; another theme's are named by slot.
	const office = palette.every((column, index) => column.base.hex === THEME[index]?.[0]);
	const names = office
		? THEME.map(([, name]) => say(name))
		: SLOT_NAMES.map((key) => translate(locale, key));
	// A variant keeps its column's name, as this picker always named it.
	grid.palette = palette.map((column, index) => ({
		...column,
		name: names[index]!,
		base: { ...column.base, label: names[index]! },
		variants: column.variants.map((swatch) => ({ ...swatch, label: names[index]! })),
	}));
	grid.standardColors = STANDARD.map(([hex, name]) => ({ hex, label: say(name) }));
	grid.themeHeading = say('Theme Colors');
	grid.standardHeading = say('Standard Colors');
	grid.moreLabel = say('More Colors…');
	if (options.noneLabel) grid.noneLabel = say(options.noneLabel);
	const input = Object.assign(document.createElement('input'), { type: 'color' });
	input.className = 'color-grid-input';
	input.tabIndex = -1;
	input.addEventListener('change', () => pick(input.value));
	grid.addEventListener('office-color-pick', (event) => {
		const { color, theme } = (event as CustomEvent<OfficeColorPick>).detail;
		pick(color, theme && wordThemePickerReference(theme.column, theme.variant));
	});
	grid.addEventListener('office-color-more', () => input.click());
	// A press on a swatch must not take the selection from the document.
	pop.addEventListener('mousedown', (event) => event.preventDefault());
	pop.append(grid, input);
	if (!mountPopover(anchor, pop, anchor)) return;
	// In a dialog the popover joins it, so the dialog's focus trap and Escape keep to it.
	anchor.closest('office-ui-dialog')?.append(pop);
	const box = anchor.getBoundingClientRect();
	pop.style.left = `${Math.max(4, box.left - 120)}px`;
	// The current (or first) swatch takes focus so the arrow keys work at once.
	grid.focus({ preventScroll: true });
}
