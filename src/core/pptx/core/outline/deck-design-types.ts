/**
 * What makes up one of the designs an outline deck can use (`deck-designs.ts`): a palette and a
 * font pair for the theme part, and the backgrounds and decoration for the master and layouts.
 * Every colour outside the palette is a reference to it, so a later theme change restyles the
 * whole deck. Lengths are CSS pixels on a 1280 x 720 slide, text sizes are points.
 *
 * @module outline/deck-design-types
 */
import type { ThemePreset } from '../builders/sdk/theme-presets';
import type { PptxThemeColorRef } from '../types/color-ref';

export interface Frame {
	x: number;
	y: number;
	width: number;
	height: number;
}

/** A shape drawn on the master or a layout. It carries no content and is marked decorative. */
export interface DecorShape extends Frame {
	/** A preset geometry (`rect`), or path data on the shape's own box. */
	preset?: string;
	path?: string;
	/** One colour, or two for a gradient from left to right. */
	fill?: PptxThemeColorRef | readonly [PptxThemeColorRef, PptxThemeColorRef];
	line?: { color: PptxThemeColorRef; width: number };
}

/** One of the full-colour slides: cover, section divider or closing. */
export interface Stage {
	background: PptxThemeColorRef;
	/** Title colour, and the colour of the lines under it. */
	text: PptxThemeColorRef;
	muted: PptxThemeColorRef;
	title: Frame;
	/** Where the text under the title starts, and its height. */
	detail: Frame;
	decor: readonly DecorShape[];
}

export interface DeckDesign extends ThemePreset {
	/** The dark slots are the backgrounds and the light ones the text (`p:clrMap`). */
	dark?: boolean;
	/** Secondary text, hairlines, and the series that step back behind a highlighted one. */
	muted: PptxThemeColorRef;
	rule: PptxThemeColorRef;
	quiet: PptxThemeColorRef;
	/** How the columns of a comparison and the takeaways beside a visual are set apart. */
	panel: 'card' | 'rule';
	/** Size of slide titles. A light face needs more, a heavy one less. */
	titleSize: number;
	titleBold: boolean;
	content: readonly DecorShape[];
	cover: Stage;
	section: Stage;
	closing: Stage;
}
