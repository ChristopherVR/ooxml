// Worksheet shapes that ODF 1.3 has an element for (see `shapes.ts`): rectangles, rounded
// rectangles, ellipses, straight lines, text boxes, and straight and elbow connectors, turned or
// not. Every other shape is reported as lost.
import { resolveThemeFillStyle, resolveThemeLineStyle } from '../../drawingml/format-scheme';
import type { DrawingColor, DrawingFill, DrawingTextSpacing } from '../../drawingml/types';
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../units/constants';
import { MIN_TWO_CELL_PIXELS } from '../layout/anchors';
import { shapeResolvedColor } from '../layout/shape-color';
import { turnedBox } from '../layout/turned-box';
import { fontFamilyName } from '../layout/style-view';
import type { DrawingObject, ThemePalette, UnsupportedDrawingObject } from '../model';
import type { ShapeNode } from '../model-shapes';
import { officeFormatScheme } from '../office-format-scheme';
import { elbowPath, elbowSegments } from './connectors';
import { LineStyles, hasLineEnd } from './write-line-ends';
import { esc } from './odf';
import { emuPoints as pt, normalTurn, placeXml, turnPoint, type OdsBox } from './transform';
import { inline } from './write-text';

const LINES = new Set(['line', 'straightConnector1']);
const CLOSED = new Set(['rect', 'roundRect', 'ellipse']);
/** Whether the shape is a line, straight or with elbows: it has no inside. */
const isLine = (geometry: string) => LINES.has(geometry) || elbowSegments(geometry) !== undefined;
const FORMATTING = 'Some shape formatting is not saved in .ods.';
const DETACHED = 'Connectors are saved in .ods without their link to the shapes they join.';
const TEXT_FORMATTING = 'Some text formatting in shapes is not saved in .ods.';
/** Saved run and paragraph properties the shape model does not hold. */
const KEPT_TEXT =
	/<a:(?:bu(?:Char|AutoNum|Blip)|highlight|hlinkClick)\b|\b(?:strike="dblStrike|cap="(?!none)|baseline="(?!0"))/;
const ALIGN: Readonly<Record<string, string>> = {
	l: 'start',
	ctr: 'center',
	r: 'end',
	just: 'justify',
};
const ANCHOR: Readonly<Record<string, string>> = { t: 'top', ctr: 'middle', b: 'bottom' };

export type WritableShape = UnsupportedDrawingObject & { shape: ShapeNode };

/** Whether .ods has an element for this drawing's shape. */
export function isWritableShape(drawing: DrawingObject): drawing is WritableShape {
	if (drawing.kind !== 'unsupported' || !drawing.shape) return false;
	const { shape } = drawing;
	const line = isLine(shape.geometry);
	// The path of an elbow connector has only horizontal and vertical lines.
	const slanted = elbowSegments(shape.geometry) && (shape.rotation ?? 0) % 90;
	return (
		(shape.kind === 'shape' || shape.kind === 'connector') &&
		(line || CLOSED.has(shape.geometry)) &&
		!(line && shape.text?.text) &&
		!slanted &&
		!shape.paths &&
		(!shape.wordArt || !!shape.officeWordArt) &&
		!shape.equationParagraphs
	);
}

/** The grid gives a level or upright line this much height or width, so it can be selected. */
const WIDENED = MIN_TWO_CELL_PIXELS * EMU_PER_PIXEL;

/** Where a shape lies before it is turned, from the box of its anchor. */
export function shapeBox({ geometry, rotation, frame }: ShapeNode, anchor: OdsBox): OdsBox {
	let { x, y, w, h } = turnedBox(anchor, rotation);
	if (isLine(geometry)) {
		if (w <= WIDENED) w = Math.min(w, frame.width);
		if (h <= WIDENED) h = Math.min(h, frame.height);
	}
	return { x, y, w, h };
}

/** An elbow connector's path in hundredths of a millimetre, in a view box where they are places. */
function pathXml(corners: readonly { x: number; y: number }[]): string {
	const unit = (emu: number) => Math.round(emu / 360);
	const all = corners.map(({ x, y }) => [unit(x), unit(y)] as const);
	const [xs, ys] = [all.map(([x]) => x), all.map(([, y]) => y)];
	const [left, top] = [Math.min(...xs), Math.min(...ys)];
	const size = (values: number[], from: number) => Math.max(1, Math.max(...values) - from);
	return ` svg:d="M${all.map((point) => point.join(' ')).join('L')}" svg:viewBox="${left} ${top} ${size(xs, left)} ${size(ys, top)}"`;
}

const spacing = ({ unit, value }: DrawingTextSpacing) =>
	unit === 'points' ? `${Number(value.toFixed(3))}pt` : `${Number((value * 100).toFixed(3))}%`;

/** Writes shapes and collects the graphic styles they use. */
export class ShapeWriter {
	private readonly styles = new Map<string, string>();
	private readonly paragraphs = new Map<string, string>();
	private readonly runs = new Map<string, string>();
	private readonly lines = new LineStyles();

	/** `placement` holds the end cell attributes; the box is in EMU, relative to the anchor cell. */
	xml(
		{ shape, sourceXml }: WritableShape,
		box: OdsBox,
		placement: string,
		theme: ThemePalette | undefined,
		loss: Set<string>,
	): string {
		const name = shape.name ? ` draw:name="${esc(shape.name)}"` : '';
		const turn = normalTurn(shape.rotation ?? 0);
		// The end cell is that of the box as drawn, which a turn moves: it is left out.
		const head = `${name} draw:style-name="${this.style(shape, theme, loss)}"${turn ? '' : placement}`;
		const desc = shape.description ? `<svg:desc>${esc(shape.description)}</svg:desc>` : '';
		const { x, y, w, h } = box;
		if (isLine(shape.geometry)) {
			const elbow = elbowSegments(shape.geometry) !== undefined;
			const [x1, x2] = shape.flipH ? [x + w, x] : [x, x + w];
			const [y1, y2] = shape.flipV ? [y + h, y] : [y, y + h];
			const corners = elbow
				? elbowPath(shape, box)
				: [turnPoint(box, turn, { x: x1, y: y1 }), turnPoint(box, turn, { x: x2, y: y2 })];
			const [start, end] = [corners[0]!, corners.at(-1)!];
			const ends = ` svg:x1="${pt(start.x)}" svg:y1="${pt(start.y)}" svg:x2="${pt(end.x)}" svg:y2="${pt(end.y)}"`;
			if (shape.kind !== 'connector' && !elbow)
				return `<draw:line${head}${ends}>${desc}</draw:line>`;
			if (sourceXml && /<a:(?:st|end)Cxn\b/.test(sourceXml)) loss.add(DETACHED);
			const path = elbow ? pathXml(corners) : '';
			return `<draw:connector${head} draw:type="${elbow ? 'standard' : 'line'}"${ends}${path}>${desc}</draw:connector>`;
		}
		const at = head + placeXml(box, turn);
		const text = shape.text?.text ?? '';
		const body = text ? this.text(shape, theme, loss) : '';
		if (text && sourceXml && KEPT_TEXT.test(sourceXml)) loss.add(TEXT_FORMATTING);
		if (shape.geometry === 'ellipse') return `<draw:ellipse${at}>${desc}${body}</draw:ellipse>`;
		const adj = Math.min(50_000, Math.max(0, shape.adjustments?.['adj'] ?? 16_667));
		const radius =
			shape.geometry === 'roundRect'
				? ` draw:corner-radius="${pt((Math.min(w, h) * adj) / 100_000)}"`
				: '';
		return shape.textBox
			? `<draw:frame${at}><draw:text-box${radius}>${body}</draw:text-box>${desc}</draw:frame>`
			: `<draw:rect${at}${radius}>${desc}${body}</draw:rect>`;
	}

	/** Paragraphs with alignment and runs; only what the shape itself sets is written. */
	private text(shape: ShapeNode, theme: ThemePalette | undefined, loss: Set<string>): string {
		return shape
			.text!.paragraphs.map((p) => {
				const align = p.align && Object.hasOwn(ALIGN, p.align) ? ALIGN[p.align] : undefined;
				if (p.align && !align) loss.add(TEXT_FORMATTING);
				// A margin in percent is one of the parent style, not of the line, as in DrawingML.
				if (p.spaceBefore?.unit === 'percent' || p.spaceAfter?.unit === 'percent')
					loss.add(TEXT_FORMATTING);
				const layout =
					(align ? ` fo:text-align="${align}"` : '') +
					(p.lineSpacing ? ` fo:line-height="${spacing(p.lineSpacing)}"` : '') +
					(p.spaceBefore?.unit === 'points' ? ` fo:margin-top="${spacing(p.spaceBefore)}"` : '') +
					(p.spaceAfter?.unit === 'points' ? ` fo:margin-bottom="${spacing(p.spaceAfter)}"` : '');
				const style = layout
					? ` text:style-name="${this.name(this.paragraphs, 'GP', `<style:paragraph-properties${layout}/>`)}"`
					: '';
				const runs = p.runs.map((own) => {
					const run = { ...p.defaultProperties, ...own };
					if (run.spacingPt) loss.add(TEXT_FORMATTING);
					const face = run.typeface?.startsWith('+')
						? theme &&
							fontFamilyName({ scheme: run.typeface.startsWith('+mj') ? 'major' : 'minor' }, theme)
						: run.typeface;
					const color = shapeResolvedColor(run.color, theme);
					const props =
						(face ? ` fo:font-family="${esc(face)}"` : '') +
						(run.sizePt ? ` fo:font-size="${run.sizePt}pt"` : '') +
						(run.bold ? ' fo:font-weight="bold"' : '') +
						(run.italic ? ' fo:font-style="italic"' : '') +
						(run.underline ? ' style:text-underline-style="solid"' : '') +
						(run.strike ? ' style:text-line-through-style="solid"' : '') +
						(color ? ` fo:color="${color.hex}"` : '');
					// Excel's line break inside a paragraph is a run of its own.
					const body = inline(run.text.replace(/\r\n?/g, '\n'));
					return props && body
						? `<text:span text:style-name="${this.name(this.runs, 'GT', `<style:text-properties${props}/>`)}">${body}</text:span>`
						: body;
				});
				return `<text:p${style}>${runs.join('')}</text:p>`;
			})
			.join('');
	}

	private name(styles: Map<string, string>, prefix: string, props: string): string {
		let name = styles.get(props);
		if (!name) styles.set(props, (name = `${prefix}${styles.size + 1}`));
		return name;
	}

	/** The markers and dashes of the lines written so far, which stand with the named styles. */
	get named(): string {
		return this.lines.named;
	}

	/** The automatic styles of the shapes written so far. */
	get automatic(): string {
		const text = (family: string, styles: ReadonlyMap<string, string>) =>
			[...styles]
				.map(
					([props, name]) =>
						`<style:style style:name="${name}" style:family="${family}">${props}</style:style>`,
				)
				.join('');
		return this.graphics + text('paragraph', this.paragraphs) + text('text', this.runs);
	}

	private get graphics(): string {
		return [...this.styles]
			.map(
				([props, name]) =>
					`<style:style style:name="${name}" style:family="graphic"><style:graphic-properties${props}/></style:style>`,
			)
			.join('');
	}

	private style(shape: ShapeNode, theme: ThemePalette | undefined, loss: Set<string>): string {
		const scheme = theme?.formatScheme ?? officeFormatScheme();
		const { fill: fillRef, line: lineRef, effect } = shape.style ?? {};
		const fill =
			shape.fill ?? (fillRef && resolveThemeFillStyle(scheme, fillRef.idx, fillRef.color));
		const line = {
			...(lineRef && resolveThemeLineStyle(scheme, lineRef.idx, lineRef.color)),
			...shape.line,
		};
		const paint = (value: DrawingFill | undefined): DrawingColor | undefined => {
			if (value?.kind === 'solid') return value.color;
			if (value && value.kind !== 'none') loss.add(FORMATTING);
			return value?.kind === 'gradient' ? value.stops[0]?.color : undefined;
		};
		const inside = shapeResolvedColor(paint(fill), theme);
		const stroke = shapeResolvedColor(paint(line.fill), theme);
		const width = line.widthEmu ?? 12_700;
		const open = isLine(shape.geometry);
		const dash = stroke && this.lines.dash(line);
		const ends = stroke && open ? this.lines.ends(line, width / EMU_PER_POINT) : '';
		if (
			(stroke && (dash === undefined || ends === undefined)) ||
			shape.shadow ||
			shape.effects?.length ||
			shape.effectDag ||
			shape.scene3d ||
			shape.shape3d ||
			(effect && effect.idx > 0 && !shape.hasExplicitEffects) ||
			(line.compound && line.compound !== 'sng') ||
			(!open && (hasLineEnd(line.headEnd) || hasLineEnd(line.tailEnd)))
		)
			loss.add(FORMATTING);
		const at = shape.text?.text ? (shape.text.anchor ?? '') : '';
		const anchor = Object.hasOwn(ANCHOR, at) ? ANCHOR[at] : undefined;
		const percent = (alpha: number) => `${Number((alpha * 100).toFixed(3))}%`;
		const props =
			(inside && !isLine(shape.geometry)
				? ` draw:fill="solid" draw:fill-color="${inside.hex}"${inside.alpha < 1 ? ` draw:opacity="${percent(inside.alpha)}"` : ''}`
				: ' draw:fill="none"') +
			(stroke
				? `${dash ?? ' draw:stroke="solid"'} svg:stroke-color="${stroke.hex}" svg:stroke-width="${pt(width)}"${ends ?? ''}${stroke.alpha < 1 ? ` svg:stroke-opacity="${percent(stroke.alpha)}"` : ''}`
				: ' draw:stroke="none"') +
			(anchor && !isLine(shape.geometry) ? ` draw:textarea-vertical-align="${anchor}"` : '');
		return this.graphic(props);
	}

	/** The graphic style that holds `props`. */
	graphic(props: string): string {
		let name = this.styles.get(props);
		if (!name) this.styles.set(props, (name = `gr${this.styles.size + 1}`));
		return name;
	}
}
