/**
 * The mixed state of the Home tab's text controls. A Home tab command reaches every selected
 * element (`inspector/text-command-fan-out`), so where the elements disagree the controls say so
 * instead of showing the first one: a toggle is half pressed and a click switches it on for all of
 * them ({@link homeToggleValue}), a drop-down is empty, a colour bar is crossed out and no
 * alignment is pressed.
 *
 * @module render/ribbon-home-mixed
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';
import type { TableCellRef } from 'ooxml-core/pptx/editor/render/table-cells-text-style';

import { elementBulletKind } from './bullet-toggle';
import { characterFormatsOf } from './character-formats';
import { isElementLocked } from './element-locks';
import { otherTargetsOf } from './inspector/mixed-target';
import { tableTextStyleOf } from './inspector/table-text-style';
import { isTextBeingEdited } from './inspector/text-command-fan-out';
import { homeFontsOf, INHERITED_FONT_SIZE } from './live-font-state';
import { paragraphStyleAtLiveSelection } from './live-paragraph-state';
import type {
	RibbonHomeControlState,
	RibbonHomeIntent,
	RibbonHomeKey,
	RibbonHomeViewState,
} from './ribbon-home-spec';

type Controls = RibbonHomeViewState['controls'];
type Style = Partial<TextStyle>;
type Readers = Readonly<Partial<Record<RibbonHomeKey, (style: Style) => unknown>>>;

export interface HomeMixedInput {
	/** Every selected element. */
	selection: readonly PptxElement[];
	/** The translated `pptx.formatPane.mixed`. */
	label: string;
	themeFonts?: { heading?: string; body?: string } | undefined;
	/** The table being worked in and its selected cells; of every other table all cells count. */
	table?: { id: string; cells: readonly TableCellRef[] | undefined } | undefined;
}

/** The format of each paragraph of `element`; a table counts as its first cell. */
function paragraphsOf(element: PptxElement): Style[] {
	const style = hasTextProperties(element)
		? (paragraphStyleAtLiveSelection(element) ?? {})
		: tableTextStyleOf(element);
	return style ? [style, ...otherTargetsOf(style)] : [];
}

const TOGGLES: Readers = {
	'home.font.bold': (style) => Boolean(style.bold),
	'home.font.italic': (style) => Boolean(style.italic),
	'home.font.underline': (style) => Boolean(style.underline),
	'home.font.strikethrough': (style) => Boolean(style.strikethrough),
	'home.font.shadow': (style) => Boolean(style.textShadowColor),
};
const CHARACTER_VALUES: Readers = {
	'home.font.characterSpacing': (style) => style.characterSpacing ?? 0,
	'home.font.fontColor': (style) => (style.color ?? '#000000').toLowerCase(),
	'home.font.highlightColor': (style) => (style.highlightColor ?? '').toLowerCase(),
};
const PARAGRAPH_VALUES: Readers = {
	'home.paragraph.lineSpacing': (style) => style.lineSpacingExactPt ?? `x${style.lineSpacing ?? 1}`,
};
/** What a table cell has not, so a table takes no part in it. */
const TEXT_BOX_VALUES: Readers = {
	'home.paragraph.textDirection': (style) => style.textDirection ?? 'horizontal',
	'home.paragraph.columns': (style) => style.columnCount ?? 1,
};
const ALIGNMENTS: readonly RibbonHomeKey[] = [
	'home.paragraph.alignLeft',
	'home.paragraph.alignCenter',
	'home.paragraph.alignRight',
	'home.paragraph.justify',
];
const LISTS = [
	['home.paragraph.bullets', 'bullet'],
	['home.paragraph.numbering', 'numbered'],
] as const;

const disagree = <T>(items: readonly T[], read: (item: T) => unknown): boolean =>
	new Set(items.map(read)).size > 1;

/**
 * `controls` of the Font, Font picker or Paragraph strip with what `input.selection` disagrees on
 * shown as mixed. The same controls for one element, and while text is being typed: a command is
 * then about that text.
 */
export function withMixedHomeState(controls: Controls, input: HomeMixedInput): Controls {
	const { label: description } = input;
	// A command leaves a locked element as it is: with it a toggle would stay half pressed for ever.
	const selection = input.selection.filter((element) => !isElementLocked(element));
	if (selection.length < 2 || isTextBeingEdited()) {
		return controls;
	}
	const cellsOf = ({ id }: PptxElement) => (id === input.table?.id ? input.table.cells : undefined);
	const next: Record<string, RibbonHomeControlState | undefined> = { ...controls };
	const change = (key: string, state: RibbonHomeControlState): void => {
		next[key] = { ...next[key], ...state };
	};
	const halfPress = (key: string): void => change(key, { pressed: 'mixed', description });
	const empty = (key: string): void => {
		const colour = next[key]?.colour;
		change(key, {
			value: '',
			description,
			...(colour && { colour: { ...colour, selectedRef: undefined, mixed: true } }),
		});
	};
	const show = (readers: Readers, styles: readonly Style[], mix: (key: string) => void): void => {
		for (const [key, read] of Object.entries(readers)) {
			if (read && key in controls && disagree(styles, read)) {
				mix(key);
			}
		}
	};

	if ('home.font.fontFamily' in controls) {
		const fonts = selection.flatMap((element) => {
			const cells = cellsOf(element);
			return homeFontsOf({
				element,
				...(input.themeFonts ? { themeFonts: input.themeFonts } : {}),
				...(cells ? { cells } : {}),
			});
		});
		if (disagree(fonts, (font) => font.family ?? font.inherited)) {
			empty('home.font.fontFamily');
		}
		if (disagree(fonts, (font) => font.size ?? INHERITED_FONT_SIZE)) {
			empty('home.font.fontSize');
		}
	}
	if ('home.font.bold' in controls) {
		const characters = selection.flatMap((element) =>
			characterFormatsOf(element, cellsOf(element)),
		);
		show(TOGGLES, characters, halfPress);
		show(CHARACTER_VALUES, characters, empty);
	}
	if ('home.paragraph.alignLeft' in controls) {
		const boxes = selection.filter(hasTextProperties);
		const paragraphs = selection.flatMap(paragraphsOf);
		show(PARAGRAPH_VALUES, paragraphs, empty);
		show(TEXT_BOX_VALUES, boxes.flatMap(paragraphsOf), empty);
		if (disagree(paragraphs, (style) => style.align ?? 'left')) {
			for (const key of ALIGNMENTS) {
				change(key, { pressed: false });
			}
		}
		// A connector never gets a list (`paragraphRewrite`).
		const kinds = boxes
			.filter((element) => element.type !== 'connector')
			.map((element) => elementBulletKind(element));
		for (const [key, kind] of LISTS) {
			if (kinds.includes('mixed') || (kinds.includes(kind) && disagree(kinds, (one) => one))) {
				halfPress(key);
			}
		}
	}
	return next as Controls;
}

/**
 * What a click on a toggle writes, `on` being what the primary element has: a half pressed toggle
 * switches on for the whole selection, as a mixed checkbox of the Format pane does.
 */
export const homeToggleValue = (intent: RibbonHomeIntent | undefined, on: boolean): boolean =>
	intent?.mixed === true || !on;
