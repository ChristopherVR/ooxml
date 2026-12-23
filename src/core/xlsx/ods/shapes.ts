// The basic drawing shapes of ODF 1.3 Part 3, 10.3.2 (rect), 10.3.3 (line), 10.3.8 (circle),
// 10.3.9 (ellipse), 10.3.10 (connector) and 10.4.3 (text box) as worksheet shapes, turned or moved
// by their `draw:transform`. Custom shapes, paths and groups are not read: `draw:type` "shall not influence the geometry" of a custom shape, so its
// name cannot stand in for the path.
import { EMU_PER_POINT } from '../../units/constants';
import type {
	DrawingColor,
	DrawingFill,
	DrawingLine,
	DrawingTextBody,
	DrawingTextRun,
	DrawingTextSpacing,
} from '../../drawingml/types';
import type { ShapeNode } from '../model-shapes';
import { readElbow } from './connectors';
import { readDash, readLineEnd } from './line-ends';
import { NS, attr, child, is, kids, lengthToPoints } from './odf';
import type { Font } from '../model';
import { cellText, MAX_CELL_TEXT } from './read-cell';
import type { OdsStyleBook } from './styles-read';
import {
	isMove,
	readTransform,
	transformBox,
	transformPoint,
	type Affine,
	type OdsBox,
} from './transform';

const APPROXIMATE = 'Some shape formatting could not be imported.';
const DETACHED = 'Connectors were imported without their link to the shapes they join.';
/** Largest coordinate read from a drawing, as for pictures. */
const MAX_POINTS = 1e7;

export interface OdsShape {
	node: ShapeNode;
	/** The box in points, relative to the anchor cell or the sheet. */
	box: OdsBox;
	/** Placed by a transform or turned: the end cell of the element is not the end of `box`. */
	turned?: true;
}

const points = (raw: string | undefined): number | undefined => {
	const value = lengthToPoints(raw);
	return value !== undefined && Math.abs(value) < MAX_POINTS ? value : undefined;
};

/** A percentage or fraction as 0..1 (`draw:opacity` is a percentage, `svg:stroke-opacity` either). */
function opacity(raw: string | undefined): number {
	const m = /^(\d+(?:\.\d*)?|\.\d+)(%?)$/.exec(raw?.trim() ?? '');
	if (!m) return 1;
	return Math.min(1, Number(m[1]) / (m[2] ? 100 : 1));
}

function color(raw: string | undefined, alpha: number): DrawingColor | undefined {
	if (!raw || !/^#[0-9a-fA-F]{6}$/.test(raw)) return undefined;
	return {
		kind: 'srgb',
		value: raw.slice(1).toUpperCase(),
		transforms: alpha < 1 ? [{ name: 'alpha', value: String(Math.round(alpha * 100_000)) }] : [],
	};
}

/**
 * The shape `el` describes, or undefined for an element this reader has no shape for. A style
 * that names no fill or stroke leaves the choice to the application; it is read as none.
 */
export function readShape(
	el: Element,
	styles: OdsStyleBook,
	warn: (message: string) => void,
): OdsShape | undefined {
	if (el.namespaceURI !== NS.draw) return undefined;
	const raw = attr(el, NS.draw, 'transform');
	const transform = raw ? readTransform(raw) : undefined;
	if (raw && !transform) return undefined;
	const textBox = is(el, NS.draw, 'frame') ? child(el, NS.draw, 'text-box') : undefined;
	const connector = is(el, NS.draw, 'connector');
	const line = connector || is(el, NS.draw, 'line');
	const round = is(el, NS.draw, 'ellipse') || is(el, NS.draw, 'circle');
	if (!textBox && !line && !round && !is(el, NS.draw, 'rect')) return undefined;
	if (round && (attr(el, NS.draw, 'kind') ?? 'full') !== 'full') return undefined;

	const node: ShapeNode = {
		kind: connector ? 'connector' : 'shape',
		geometry: line ? 'line' : round ? 'ellipse' : 'rect',
		frame: { x: 0, y: 0, width: 0, height: 0 },
	};
	let box: OdsBox = { x: 0, y: 0, w: 0, h: 0 };
	if (line) {
		const placed = readLineShape(el, transform);
		if (!placed) return undefined;
		Object.assign(node, placed.shape);
		box = placed.box;
		if (attr(el, NS.draw, 'start-shape') || attr(el, NS.draw, 'end-shape')) warn(DETACHED);
	} else {
		// Circles may give a centre and radii instead of a box (`svg:cx`, `svg:r`, `svg:rx`).
		const r = round ? points(attr(el, NS.svg, 'r')) : undefined;
		const rx = round ? (points(attr(el, NS.svg, 'rx')) ?? r) : undefined;
		const ry = round ? (points(attr(el, NS.svg, 'ry')) ?? r) : undefined;
		const w = points(attr(el, NS.svg, 'width')) ?? (rx && rx * 2);
		const h =
			points(attr(el, NS.svg, 'height')) ??
			(ry && ry * 2) ??
			points(attr(textBox, NS.fo, 'min-height'));
		if (!w || !h || w < 0 || h < 0) return undefined;
		const cx = points(attr(el, NS.svg, 'cx'));
		const cy = points(attr(el, NS.svg, 'cy'));
		box.x = points(attr(el, NS.svg, 'x')) ?? (cx === undefined ? 0 : cx - w / 2);
		box.y = points(attr(el, NS.svg, 'y')) ?? (cy === undefined ? 0 : cy - h / 2);
		box.w = w;
		box.h = h;
		const radius = points(attr(textBox ?? el, NS.draw, 'corner-radius'));
		if (!round && radius && radius > 0) {
			node.geometry = 'roundRect';
			node.adjustments = {
				adj: Math.min(50_000, Math.round((radius / Math.min(w, h)) * 100_000)),
			};
		}
		if (transform) {
			const placed = transformBox(transform, box);
			if (!placed) return undefined;
			box = placed.box;
			if (placed.rotation) node.rotation = placed.rotation;
			if (placed.flipV) node.flipV = true;
		}
	}
	node.frame.width = Math.round(box.w * EMU_PER_POINT);
	node.frame.height = Math.round(box.h * EMU_PER_POINT);

	const props = styles.graphic(attr(el, NS.draw, 'style-name'));
	if (!line) node.fill = readFill(props, warn);
	node.line = readLine(props, line, styles, warn);
	// A text box holds block content: lists and tables have no counterpart in a sheet shape.
	const holder = textBox ?? el;
	const { text } = cellText(holder);
	if (textBox || text) {
		if (line) warn(APPROXIMATE);
		else {
			node.textBox = true;
			node.text = readShapeText(holder, styles, props, warn);
		}
	}
	const name = attr(el, NS.draw, 'name');
	const description = child(el, NS.svg, 'desc')?.textContent;
	if (name) node.name = name;
	if (description) node.description = description;
	return { node, box, ...((transform || node.rotation) && { turned: true as const }) };
}

/** A line or connector: its box, and the shape that runs through it from start to end. */
function readLineShape(
	el: Element,
	transform: Affine | undefined,
): { shape: Partial<ShapeNode>; box: OdsBox } | undefined {
	const [x1, y1, x2, y2] = ['x1', 'y1', 'x2', 'y2'].map((key) => points(attr(el, NS.svg, key)));
	if (x1 === undefined || y1 === undefined || x2 === undefined || y2 === undefined)
		return undefined;
	const move = (x: number, y: number) => (transform ? transformPoint(transform, x, y) : { x, y });
	const [start, end] = [move(x1, y1), move(x2, y2)];
	const connector = is(el, NS.draw, 'connector');
	const type = connector ? (attr(el, NS.draw, 'type') ?? 'standard') : 'line';
	if (type === 'standard' && (!transform || isMove(transform))) return readElbow(el, start, end);
	if (type !== 'line') return undefined;
	return {
		shape: {
			geometry: connector ? 'straightConnector1' : 'line',
			...(end.x < start.x && { flipH: true }),
			...(end.y < start.y && { flipV: true }),
		},
		box: {
			x: Math.min(start.x, end.x),
			y: Math.min(start.y, end.y),
			w: Math.abs(end.x - start.x),
			h: Math.abs(end.y - start.y),
		},
	};
}

const ALIGN: Readonly<Record<string, string>> = {
	start: 'l',
	left: 'l',
	center: 'ctr',
	end: 'r',
	right: 'r',
	justify: 'just',
};
const ANCHOR: Readonly<Record<string, string>> = { top: 't', middle: 'ctr', bottom: 'b' };

function textRun(text: string, font: Font, partial: () => void): DrawingTextRun {
	if (font.vertAlign) partial();
	const value = color(font.color?.rgb && `#${font.color.rgb.slice(-6)}`, 1);
	return {
		text,
		...(font.size ? { sizePt: font.size } : {}),
		...(font.bold ? { bold: true } : {}),
		...(font.italic ? { italic: true } : {}),
		...(font.underline ? { underline: true } : {}),
		...(font.strike ? { strike: true } : {}),
		...(font.name ? { typeface: font.name } : {}),
		...(value ? { color: value } : {}),
	};
}

/** A line height or margin; nothing for one that changes nothing or is out of DrawingML's range. */
function spacing(raw: string | undefined): DrawingTextSpacing | undefined {
	const percent = /^(\d+(?:\.\d+)?)%$/.exec(raw?.trim() ?? '');
	if (percent) {
		const value = Math.round(Number(percent[1]) * 1_000) / 100_000;
		return value > 0 && value <= 132 && value !== 1 ? { unit: 'percent', value } : undefined;
	}
	const value = Math.round((lengthToPoints(raw) ?? 0) * 100) / 100;
	return value > 0 && value <= 1_584 ? { unit: 'points', value } : undefined;
}

/** Paragraphs with their alignment and the character formatting a sheet shape can hold. */
function readShapeText(
	holder: Element,
	styles: OdsStyleBook,
	props: ReadonlyMap<string, string>,
	warn: (message: string) => void,
): DrawingTextBody {
	const partial = () => warn('Some text formatting in shapes could not be imported.');
	const paragraphs: DrawingTextBody['paragraphs'] = [];
	const lines: string[] = [];
	let room = MAX_CELL_TEXT;
	for (const kid of kids(holder)) {
		if (kid.namespaceURI !== NS.text) continue;
		if (kid.localName !== 'p' && kid.localName !== 'h') {
			partial();
			continue;
		}
		if (room <= 0) break;
		const name = attr(kid, NS.text, 'style-name');
		const style = name ? styles.paragraph(name) : undefined;
		const base = style?.font ?? {};
		const read = cellText(kid, styles, base, undefined, kid);
		const align = Object.hasOwn(ALIGN, style?.align ?? '') ? ALIGN[style!.align!] : undefined;
		const lineSpacing = spacing(style?.lineHeight);
		// A margin in percent is one of the parent style, which DrawingML has no word for.
		const [spaceBefore, spaceAfter] = [style?.before, style?.after].map((margin) => {
			if (margin?.includes('%') && Number.parseFloat(margin)) partial();
			return margin?.includes('%') ? undefined : spacing(margin);
		});
		const begin = () => {
			paragraphs.push({
				...(align ? { align } : {}),
				...(lineSpacing ? { lineSpacing } : {}),
				runs: [],
			});
			lines.push('');
		};
		begin();
		// A line break starts a paragraph here, without the space around the whole.
		if (spaceBefore) paragraphs.at(-1)!.spaceBefore = spaceBefore;
		for (const run of read.runs ?? [{ text: read.text }])
			for (const [i, part] of run.text.slice(0, room).split('\n').entries()) {
				if (i) begin();
				room -= part.length + 1;
				if (!part) continue;
				paragraphs.at(-1)!.runs.push(textRun(part, run.font ?? base, partial));
				lines.push(lines.pop() + part);
			}
		if (spaceAfter) paragraphs.at(-1)!.spaceAfter = spaceAfter;
	}
	if (!paragraphs.length) paragraphs.push({ runs: [] });
	const vertical = props.get('graphic:textarea-vertical-align') ?? '';
	return {
		text: lines.join('\n'),
		paragraphs,
		...(Object.hasOwn(ANCHOR, vertical) ? { anchor: ANCHOR[vertical]! } : {}),
	};
}

function readFill(
	props: ReadonlyMap<string, string>,
	warn: (message: string) => void,
): DrawingFill {
	const kind = props.get('graphic:fill');
	const solid = color(props.get('graphic:fill-color'), opacity(props.get('graphic:opacity')));
	if (kind === 'none' || (!kind && !solid)) return { kind: 'none' };
	if (kind && kind !== 'solid') warn(APPROXIMATE);
	return solid ? { kind: 'solid', color: solid } : { kind: 'none' };
}

function readLine(
	props: ReadonlyMap<string, string>,
	open: boolean,
	styles: OdsStyleBook,
	warn: (message: string) => void,
): DrawingLine {
	const kind = props.get('graphic:stroke');
	const stroke = color(
		props.get('graphic:stroke-color'),
		opacity(props.get('graphic:stroke-opacity')),
	);
	if (kind === 'none' || (!kind && !stroke && !open)) return { fill: { kind: 'none' } };
	const width = points(props.get('graphic:stroke-width'));
	// A line without a width is drawn as thin as can be; its ends and dashes need some width.
	const thickness = width && width > 0 ? width : 0.75;
	const partial = () => warn(APPROXIMATE);
	const dash =
		kind === 'dash'
			? readDash(styles.drawing('stroke-dash', props.get('graphic:stroke-dash')), thickness)
			: undefined;
	if (kind === 'dash' && !dash) partial();
	const end = (side: 'start' | 'end') => {
		const name = open ? props.get(`graphic:marker-${side}`) : undefined;
		const size = props.get(`graphic:marker-${side}-width`);
		return readLineEnd(name, styles.drawing('marker', name), size, thickness, partial);
	};
	const [headEnd, tailEnd] = [end('start'), end('end')];
	return {
		...dash,
		...(headEnd ? { headEnd } : {}),
		...(tailEnd ? { tailEnd } : {}),
		fill: { kind: 'solid', color: stroke ?? { kind: 'srgb', value: '000000', transforms: [] } },
		...(width !== undefined && width >= 0
			? { widthEmu: Math.min(20_116_800, Math.round(width * EMU_PER_POINT)) }
			: {}),
	};
}
