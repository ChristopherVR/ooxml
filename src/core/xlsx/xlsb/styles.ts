// The style sheet part (`xl/styles.bin`, [MS-XLSB] 2.1.7.50): number formats, fonts, fills,
// borders, cell and style XFs and named styles, resolved into the model's cell styles the same way
// the SpreadsheetML reader resolves `styles.xml`.
import type {
	Alignment,
	Border,
	BorderEdge,
	BorderStyle,
	CellStyle,
	Color,
	Fill,
	Font,
	HorizontalAlignment,
	PatternType,
	UnderlineStyle,
	VerticalAlignment,
	Workbook,
} from '../model';
import { builtinFormat } from '../read/builtin-formats';
import { styleKey } from '../styles';
import { defaultCellStyle } from '../workbook';
import { RT } from './ids';
import { Cursor, readRecords, type XlsbColor } from './records';

export interface XlsbStyles {
	styles: CellStyle[];
	/** Cell XF index to {@link XlsbStyles.styles} index. */
	xfMap: number[];
	namedStyles: Workbook['namedStyles'];
	/** Fonts by index, for rich text runs. */
	fonts: Font[];
}

/** A model colour; automatic colours are left unset so the default applies. */
export function toColor(color: XlsbColor): Color | undefined {
	const tint = color.tint ? { tint: color.tint } : {};
	if (color.kind === 'theme') return { theme: color.index, ...tint };
	if (color.kind === 'rgb') {
		const alpha = color.alpha.toString(16).padStart(2, '0').toUpperCase();
		return { rgb: `${alpha}${color.rgb}`, ...tint };
	}
	if (color.kind === 'indexed') return { indexed: color.index, ...tint };
	return undefined;
}

const UNDERLINES: Readonly<Record<number, UnderlineStyle>> = {
	1: 'single',
	2: 'double',
	0x21: 'singleAccounting',
	0x22: 'doubleAccounting',
};

/** `BrtFont`. */
export function readFont(cursor: Cursor): Font {
	const size = cursor.u16() / 20;
	const flags = cursor.u16();
	const weight = cursor.u16();
	const script = cursor.u16();
	const underline = cursor.u8();
	const family = cursor.u8();
	cursor.skip(2);
	const color = toColor(cursor.color());
	const scheme = cursor.u8();
	const font: Font = { name: cursor.wide(), size };
	if (weight >= 700) font.bold = true;
	if (flags & 0x02) font.italic = true;
	if (flags & 0x08) font.strike = true;
	const u = UNDERLINES[underline];
	if (u) font.underline = u;
	if (script === 1) font.vertAlign = 'superscript';
	else if (script === 2) font.vertAlign = 'subscript';
	if (family) font.family = family;
	if (color) font.color = color;
	if (scheme === 1) font.scheme = 'major';
	else if (scheme === 2) font.scheme = 'minor';
	return font;
}

const PATTERNS: readonly PatternType[] = [
	'none',
	'solid',
	'mediumGray',
	'darkGray',
	'lightGray',
	'darkHorizontal',
	'darkVertical',
	'darkDown',
	'darkUp',
	'darkGrid',
	'darkTrellis',
	'lightHorizontal',
	'lightVertical',
	'lightDown',
	'lightUp',
	'lightGrid',
	'lightTrellis',
	'gray125',
	'gray0625',
];

/** `BrtFill`: a pattern, or a linear or path gradient (`fls` 40). */
function readFill(cursor: Cursor): Fill {
	const pattern = cursor.u32();
	const fore = toColor(cursor.color());
	const back = toColor(cursor.color());
	if (pattern === 40) {
		const path = cursor.u32() === 1;
		const degree = cursor.f64();
		// The fill-to rectangle of a path gradient is not part of the model.
		cursor.skip(32);
		const stops: { position: number; color: Color }[] = [];
		const count = cursor.u32();
		if (count * 16 > cursor.remaining) cursor.skip(cursor.remaining + 1);
		for (let i = 0; i < count; i++) {
			const color = toColor(cursor.color());
			const position = cursor.f64();
			if (color) stops.push({ position, color });
		}
		const fill: Fill = { type: 'gradient', gradient: path ? 'path' : 'linear', stops };
		if (!path && degree) fill.degree = degree;
		return fill;
	}
	const type = PATTERNS[pattern] ?? 'none';
	if (type === 'none') return { type: 'pattern', pattern: 'none' };
	const fill: Fill = { type: 'pattern', pattern: type };
	if (fore) fill.fgColor = fore;
	// The system colours (64 foreground, 65 background) are the defaults SpreadsheetML leaves out.
	const system = back && Object.keys(back).length === 1 && back.indexed;
	if (back && !(system === 65 || (type === 'solid' && system === 64))) fill.bgColor = back;
	return fill;
}

const BORDER_STYLES: readonly (BorderStyle | undefined)[] = [
	undefined,
	'thin',
	'medium',
	'dashed',
	'dotted',
	'thick',
	'double',
	'hair',
	'mediumDashed',
	'dashDot',
	'mediumDashDot',
	'dashDotDot',
	'mediumDashDotDot',
	'slantDashDot',
];

function readEdge(cursor: Cursor): BorderEdge | undefined {
	const style = BORDER_STYLES[cursor.u8()];
	cursor.skip(1);
	const color = toColor(cursor.color());
	if (!style) return undefined;
	return color ? { style, color } : { style };
}

/** `BrtBorder`: diagonal flags, then the top, bottom, left, right and diagonal edges. */
function readBorder(cursor: Cursor): Border {
	const flags = cursor.u8();
	const border: Border = {};
	for (const side of ['top', 'bottom', 'left', 'right', 'diagonal'] as const) {
		const edge = readEdge(cursor);
		if (edge) border[side] = edge;
	}
	if (border.diagonal) {
		if (flags & 0x01) border.diagonalDown = true;
		if (flags & 0x02) border.diagonalUp = true;
	}
	return border;
}

const HORIZONTAL: readonly (HorizontalAlignment | undefined)[] = [
	undefined,
	'left',
	'center',
	'right',
	'fill',
	'justify',
	'centerContinuous',
	'distributed',
];
const VERTICAL: readonly (VerticalAlignment | undefined)[] = [
	'top',
	'center',
	undefined,
	'justify',
	'distributed',
];

interface Xf {
	parent: number;
	format: number;
	font: number;
	fill: number;
	border: number;
	rotation: number;
	indent: number;
	flags: number;
}

/** `BrtXF`. */
function readXf(cursor: Cursor): Xf {
	return {
		parent: cursor.u16(),
		format: cursor.u16(),
		font: cursor.u16(),
		fill: cursor.u16(),
		border: cursor.u16(),
		rotation: cursor.u8(),
		indent: cursor.u8(),
		flags: cursor.u16(),
	};
}

function alignment(xf: Xf): Alignment | undefined {
	const out: Alignment = {};
	const horizontal = HORIZONTAL[xf.flags & 0x07];
	if (horizontal) out.horizontal = horizontal;
	const vertical = VERTICAL[(xf.flags >> 3) & 0x07];
	if (vertical) out.vertical = vertical;
	if (xf.flags & 0x40) out.wrapText = true;
	if (xf.flags & 0x100) out.shrinkToFit = true;
	if (xf.indent) out.indent = xf.indent;
	if (xf.rotation) out.textRotation = xf.rotation;
	const order = (xf.flags >> 10) & 0x03;
	if (order) out.readingOrder = order;
	return Object.keys(out).length ? out : undefined;
}

/** Reads `xl/styles.bin`; an absent part gives the default style table. */
export function readStyles(
	bytes: Uint8Array | undefined,
	part: string,
	maxRecords: number,
	warn: (message: string) => void,
): XlsbStyles {
	const fallback = defaultCellStyle();
	if (!bytes)
		return {
			styles: [fallback],
			xfMap: [0],
			namedStyles: [{ name: 'Normal', style: defaultCellStyle(), builtinId: 0 }],
			fonts: [fallback.font],
		};
	const formats = new Map<number, string>();
	const fonts: Font[] = [];
	const fills: Fill[] = [];
	const borders: Border[] = [];
	const styleXfs: Xf[] = [];
	const cellXfs: Xf[] = [];
	const named: { xf: number; name: string; builtinId?: number }[] = [];
	let xfList: Xf[] | undefined;
	for (const record of readRecords(bytes, part, maxRecords)) {
		const cursor = new Cursor(record.data, part);
		switch (record.type) {
			case RT.fmt:
				formats.set(cursor.u16(), cursor.wide());
				break;
			case RT.font:
				fonts.push(readFont(cursor));
				break;
			case RT.fill:
				fills.push(readFill(cursor));
				break;
			case RT.border:
				borders.push(readBorder(cursor));
				break;
			case RT.beginCellStyleXfs:
				xfList = styleXfs;
				break;
			case RT.beginCellXfs:
				xfList = cellXfs;
				break;
			case RT.xf:
				xfList?.push(readXf(cursor));
				break;
			case RT.style: {
				const xf = cursor.u32();
				const flags = cursor.u16();
				const builtinId = cursor.u8();
				cursor.skip(1);
				const entry: (typeof named)[number] = { xf, name: cursor.wide() };
				if (flags & 0x01) entry.builtinId = builtinId;
				named.push(entry);
				break;
			}
		}
	}
	const formatOf = (id: number): string => {
		const code = formats.get(id) ?? builtinFormat(id);
		if (code !== undefined) return code;
		warn(`Unknown number format id ${id}; using General.`);
		return 'General';
	};
	const resolve = (xf: Xf): CellStyle => {
		const style: CellStyle = {
			font: fonts[xf.font] ?? fonts[0] ?? fallback.font,
			fill: fills[xf.fill] ?? { type: 'pattern', pattern: 'none' },
			border: borders[xf.border] ?? {},
			numFmt: formatOf(xf.format),
		};
		const declared = formats.get(xf.format);
		if (declared !== undefined) style.declaredNumFmt = declared;
		const align = alignment(xf);
		if (align) style.alignment = align;
		const protection = {
			...(xf.flags & 0x1000 ? {} : { locked: false }),
			...(xf.flags & 0x2000 ? { hidden: true } : {}),
		};
		if (Object.keys(protection).length) style.protection = protection;
		if (xf.flags & 0x8000) style.quotePrefix = true;
		if (xf.flags & 0x4000) style.pivotButton = true;
		return style;
	};

	const namedStyles: Workbook['namedStyles'] = [];
	const namesByXf = new Map<number, string>();
	for (const entry of named) {
		const source = styleXfs[entry.xf];
		const style = source ? resolve(source) : fallback;
		const item: Workbook['namedStyles'][number] = { name: entry.name, style };
		if (entry.builtinId !== undefined) item.builtinId = entry.builtinId;
		if (!namesByXf.has(entry.xf)) namesByXf.set(entry.xf, entry.name);
		namedStyles.push(item);
	}
	const normalAt = namedStyles.findIndex((entry) => entry.builtinId === 0);
	if (normalAt > 0) namedStyles.unshift(...namedStyles.splice(normalAt, 1));
	if (!namedStyles.some((entry) => entry.name === 'Normal')) {
		const first = styleXfs[0];
		namedStyles.unshift({
			name: 'Normal',
			style: first ? resolve(first) : defaultCellStyle(),
			builtinId: 0,
		});
	}

	const styles: CellStyle[] = [];
	const keys = new Map<string, number>();
	const xfMap: number[] = [];
	for (const xf of cellXfs) {
		const style = resolve(xf);
		const name = namesByXf.get(xf.parent);
		if (name && xf.parent !== 0 && name !== 'Normal') style.cellStyleName = name;
		const key = styleKey(style);
		let index = keys.get(key);
		if (index === undefined) {
			index = styles.length;
			styles.push(style);
			keys.set(key, index);
		}
		xfMap.push(index);
	}
	if (!styles.length) {
		styles.push(fallback);
		xfMap.push(0);
	}
	return { styles, xfMap, namedStyles, fonts: fonts.length ? fonts : [fallback.font] };
}
