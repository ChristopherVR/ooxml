// The printable model of a mail body: paragraphs of styled runs and pictures, rules, decorated
// boxes (`div`, `blockquote`, `body` with a background, border or padding) and tables. Lengths
// are in points unless a field says otherwise.

import type { Sides, TextAlign } from './computed-style';
import type { EmailBackgroundImage } from './css-background';
import type { EmailGrid, EmailGridPlace } from './css-grid';
import type { CssWidth, EmailBorder } from './css-values';

export type { CssWidth, EmailBorder } from './css-values';
export type { EmailBackgroundImage } from './css-background';
export type { Sides, TextAlign } from './computed-style';

export interface EmailTextStyle {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	monospace?: boolean;
	/** `RRGGBB`. */
	color?: string;
	href?: string;
	/** Points; the paragraph's size when unset. */
	size?: number;
	/** The CSS `font-family` list, comma separated. */
	family?: string;
	/** `RRGGBB` behind the text (a link styled as a button, a highlighted span). */
	background?: string;
	/** How far the background reaches above and below the line, in points. */
	backgroundPad?: number;
}

export type EmailInline =
	| ({ kind: 'text'; text: string } & EmailTextStyle)
	/** `width` and `height` are CSS pixels. */
	| { kind: 'image'; src: string; alt?: string; width?: number; height?: number }
	/** An `<svg>` element as written, with the text style it inherits; sizes are CSS pixels. */
	| ({
			kind: 'drawing';
			markup: string;
			alt?: string;
			width?: number;
			height?: number;
			/** Its width over its height, from its view box. */
			ratio?: number;
			/** A width in percent of the line; a drawing with a ratio and no size fills it. */
			percent?: number;
	  } & EmailTextStyle)
	| { kind: 'break' }
	/** Horizontal room, such as an inline element's padding, painted with its background. */
	| { kind: 'space'; width: number; background?: string; backgroundPad?: number };

export interface EmailBoxStyle {
	/** `RRGGBB`. */
	background?: string;
	/** A `cid:` or `data:` picture painted over the background colour. */
	backgroundImage?: EmailBackgroundImage;
	borders?: Sides<EmailBorder | undefined>;
	padding?: Sides<number>;
	marginLeft?: number;
	marginRight?: number;
	width?: CssWidth;
	maxWidth?: number;
	/** The least height of the content, in points (CSS `height`; content never overflows). */
	height?: number;
	/** Where a box narrower than its container sits. */
	align?: 'left' | 'center' | 'right';
	/** A floated box or table: the content after it flows beside it. */
	float?: 'left' | 'right';
}

/** Vertical margins, collapsed with the neighbouring block's, and `clear`. */
export interface EmailBlockSpacing {
	spaceBefore?: number;
	spaceAfter?: number;
	/** The block starts below the floats before it (CSS `clear`, `<br clear>`). */
	clear?: boolean;
}

export interface EmailParagraph extends EmailBlockSpacing {
	kind: 'paragraph';
	inlines: EmailInline[];
	/** List and quote nesting, in steps. */
	indent: number;
	/** A list item's bullet or number. */
	marker?: string;
	heading?: number;
	preformatted?: boolean;
	align?: TextAlign;
	/** The base direction it declares (`dir`, CSS `direction`); its first strong letter's otherwise. */
	direction?: 'ltr' | 'rtl';
	/** The font size of the paragraph's own text, in points, when it is not the body size. */
	size?: number;
}

export interface EmailTableCell {
	blocks: EmailBlock[];
	colSpan: number;
	/** Rows occupied, including this one. Limited to the source row group. */
	rowSpan?: number;
	style: EmailBoxStyle;
	valign: 'top' | 'middle' | 'bottom';
	/** The minimum height, in points. */
	height?: number;
	/** A flex item's `flex-grow`: the room left in the row goes to growing cells in proportion. */
	grow?: number;
	/** The lines a grid item is put between; without them it goes where there is room. */
	place?: EmailGridPlace;
}

export interface EmailTableRow {
	cells: EmailTableCell[];
	background?: string;
	height?: number;
}

/** How boxes side by side (flex items, `inline-block` boxes) are set. */
export interface EmailBoxRow {
	/** The room between the boxes of a line, and between the lines, in points. */
	gap: number;
	rowGap: number;
	/** Boxes that do not fit go on to a next line, below or above; without it, one line holds all. */
	wrap?: 'down' | 'up';
	/** Where the room left on a line goes (`justify-content: space-between` and the like). */
	spread?: 'between' | 'around' | 'evenly';
}

export type EmailBlock =
	| EmailParagraph
	| ({ kind: 'rule'; color?: string; thickness?: number } & EmailBlockSpacing)
	| ({ kind: 'box'; blocks: EmailBlock[]; style: EmailBoxStyle } & EmailBlockSpacing)
	| ({
			kind: 'table';
			rows: EmailTableRow[];
			style: EmailBoxStyle;
			/** The gap between cells and around them (`cellspacing`); 0 when borders collapse. */
			cellSpacing: number;
			collapse: boolean;
			/** Columns run from right to left. */
			rtl?: boolean;
			/** The cells of its one row are boxes side by side, set in lines by the layout. */
			boxes?: EmailBoxRow;
			/** The cells of its one row are the items of a grid, set in rows and columns by the layout. */
			grid?: EmailGrid;
			/** The widths of its columns in points, when the layout of a grid has settled them. */
			widths?: number[];
	  } & EmailBlockSpacing);

export type EmailTable = Extract<EmailBlock, { kind: 'table' }>;

export interface EmailHtmlFlow {
	blocks: EmailBlock[];
	/** Features the flow drops or simplifies, for the export report. */
	simplified: string[];
}
