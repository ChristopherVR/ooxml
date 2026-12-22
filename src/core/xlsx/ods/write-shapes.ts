// Worksheet shapes that ODF 1.3 has an element for (see `shapes.ts`): rectangles, rounded
// rectangles, ellipses, straight lines and text boxes. Every other shape is reported as lost.
import { resolveThemeFillStyle, resolveThemeLineStyle } from '../../drawingml/format-scheme';
import type { DrawingColor, DrawingFill } from '../../drawingml/types';
import { EMU_PER_POINT } from '../../units/constants';
import { shapeResolvedColor } from '../layout/shape-color';
import type { DrawingObject, ThemePalette, UnsupportedDrawingObject } from '../model';
import type { ShapeNode } from '../model-shapes';
import { officeFormatScheme } from '../office-format-scheme';
import { esc } from './odf';
import { paragraphs } from './write-text';

const LINES = new Set(['line', 'straightConnector1']);
const CLOSED = new Set(['rect', 'roundRect', 'ellipse']);
const FORMATTING = 'Some shape formatting is not saved in .ods.';

export type WritableShape = UnsupportedDrawingObject & { shape: ShapeNode };

/** Whether .ods has an element for this drawing's shape. */
export function isWritableShape(drawing: DrawingObject): drawing is WritableShape {
	if (drawing.kind !== 'unsupported' || !drawing.shape) return false;
	const { shape } = drawing;
	const line = LINES.has(shape.geometry);
	return (
		(shape.kind === 'shape' || shape.kind === 'connector') &&
		(line || CLOSED.has(shape.geometry)) &&
		!(line && shape.text?.text) &&
		!shape.rotation &&
		!shape.paths &&
		!shape.wordArt &&
		!shape.equationParagraphs
	);
}

const pt = (emu: number) => `${Number((emu / EMU_PER_POINT).toFixed(6))}pt`;

/** Writes shapes and collects the graphic styles they use. */
export class ShapeWriter {
	private readonly styles = new Map<string, string>();

	/** `placement` holds the end cell attributes; the box is in EMU, relative to the anchor cell. */
	xml(
		{ shape, sourceXml }: WritableShape,
		box: { x: number; y: number; w: number; h: number },
		placement: string,
		theme: ThemePalette | undefined,
		loss: Set<string>,
	): string {
		const name = shape.name ? ` draw:name="${esc(shape.name)}"` : '';
		const head = `${name} draw:style-name="${this.style(shape, theme, loss)}"${placement}`;
		const desc = shape.description ? `<svg:desc>${esc(shape.description)}</svg:desc>` : '';
		const { x, y, w, h } = box;
		if (LINES.has(shape.geometry)) {
			const [x1, x2] = shape.flipH ? [x + w, x] : [x, x + w];
			const [y1, y2] = shape.flipV ? [y + h, y] : [y, y + h];
			return `<draw:line${head} svg:x1="${pt(x1)}" svg:y1="${pt(y1)}" svg:x2="${pt(x2)}" svg:y2="${pt(y2)}">${desc}</draw:line>`;
		}
		const at = `${head} svg:x="${pt(x)}" svg:y="${pt(y)}" svg:width="${pt(w)}" svg:height="${pt(h)}"`;
		const text = shape.text?.text ?? '';
		const body = text ? paragraphs(text.replace(/\r\n?/g, '\n')) : '';
		if (text && sourceXml) loss.add('Text in shapes is saved in .ods without its formatting.');
		if (shape.geometry === 'ellipse') return `<draw:ellipse${at}>${desc}${body}</draw:ellipse>`;
		const adj = Math.min(50_000, Math.max(0, shape.adjustments?.['adj'] ?? 16_667));
		const corner =
			shape.geometry === 'roundRect'
				? ` draw:corner-radius="${pt((Math.min(w, h) * adj) / 100_000)}"`
				: '';
		return shape.textBox
			? `<draw:frame${at}><draw:text-box${corner}>${body}</draw:text-box>${desc}</draw:frame>`
			: `<draw:rect${at}${corner}>${desc}${body}</draw:rect>`;
	}

	/** The automatic styles of the shapes written so far. */
	get automatic(): string {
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
		if (
			shape.shadow ||
			shape.effects?.length ||
			shape.effectDag ||
			shape.scene3d ||
			shape.shape3d ||
			(effect && effect.idx > 0 && !shape.hasExplicitEffects) ||
			(line.dash && line.dash !== 'solid') ||
			line.customDash ||
			(line.compound && line.compound !== 'sng') ||
			[line.headEnd, line.tailEnd].some((end) => end?.type && end.type !== 'none')
		)
			loss.add(FORMATTING);
		const percent = (alpha: number) => `${Number((alpha * 100).toFixed(3))}%`;
		const props =
			(inside && !LINES.has(shape.geometry)
				? ` draw:fill="solid" draw:fill-color="${inside.hex}"${inside.alpha < 1 ? ` draw:opacity="${percent(inside.alpha)}"` : ''}`
				: ' draw:fill="none"') +
			(stroke
				? ` draw:stroke="solid" svg:stroke-color="${stroke.hex}" svg:stroke-width="${pt(line.widthEmu ?? 12_700)}"${stroke.alpha < 1 ? ` svg:stroke-opacity="${percent(stroke.alpha)}"` : ''}`
				: ' draw:stroke="none"');
		let name = this.styles.get(props);
		if (!name) this.styles.set(props, (name = `gr${this.styles.size + 1}`));
		return name;
	}
}
