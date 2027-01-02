// The style of an element of a mail body's drawing: its attributes, the body's `<style>` rules and its
// own `style`, as the values that the PDF writer reads.

import { DRAWING_PRESET_COLORS } from '../drawingml/preset-colors';
import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../geometry/affine';
import { parseDeclarations } from '../text/css-rules';
import { cssColor } from './css-values';
import { sheetDeclarations, type EmailStyleSheet } from './html-style';
import type { PdfWriter } from './pdf-flow';
import { percent, pixels } from './svg-lengths';

/**
 * The longest value any attribute but path data and the address of a picture may have. All others
 * are read again for every shape that inherits them or refers to what has them.
 */
export const MAX_VALUE = 1024;

export const INHERITED = (
	'color fill fill-opacity fill-rule stroke stroke-width stroke-opacity stroke-linecap ' +
	'stroke-linejoin stroke-miterlimit stroke-dasharray stroke-dashoffset marker-start marker-end ' +
	'clip-rule visibility font-family font-size font-weight font-style letter-spacing text-anchor'
).split(' ');
export const OWN = (
	'opacity display clip-path mask mask-type filter transform stop-color stop-opacity ' +
	'text-decoration dominant-baseline overflow'
).split(' ');
export const PROPERTIES = new Set([...INHERITED, ...OWN]);
const COLORS = new Set(['fill', 'stroke', 'stop-color', 'color']);
/** Black for a colour that cannot be read. No value a message gives ends with a space. */
const UNREADABLE = '#000000 ';

export type Properties = Record<string, string | undefined>;

/** A long list of transforms as one matrix. */
export function shortTransform(writer: PdfWriter, value: string): string | undefined {
	try {
		const matrices = writer.parseTransform(value);
		const matrix = matrices.reduce<AffineMatrix>(composeAffine, IDENTITY_AFFINE);
		return matrix.every(Number.isFinite) ? `matrix(${matrix.join(' ')})` : undefined;
	} catch {
		return undefined;
	}
}

export class SvgStyles {
	/** What has a style that is not read, or is not drawn as it says. */
	readonly strange = new Set<Element>();
	constructor(
		readonly context: { writer: PdfWriter; sheet: EmailStyleSheet; simplified: boolean },
		/** Takes an element with a value that is left out. */
		readonly report: (element: Element) => void,
		/** What is drawn as written, for a drawing with masks. */
		readonly exact?: typeof import('./svg-exact'),
	) {}

	/**
	 * Presentation attributes, then style rules, then the `style` attribute. `drawn` is what is drawn
	 * with them, when that is not `element`.
	 */
	read(element: Element, drawn = element): Properties {
		const attrs = new Map<string, string>();
		for (const name of ['class', 'id']) {
			const value = element.getAttribute(name);
			if (value) attrs.set(name, value);
		}
		const own: Properties = {};
		let masks = false;
		const take = (named: string, raw: string) => {
			const value = raw.trim();
			const property = named === '-webkit-mask' ? 'mask' : named;
			if (!PROPERTIES.has(property)) {
				// How a mask is laid on is not read.
				if (/^(?:-webkit-)?mask/.test(property)) masks = true;
				if (this.exact?.isIdle(property) === false) this.strange.add(drawn);
				return;
			}
			if (!value) return;
			if (/^inherit$/i.test(value)) {
				if (!INHERITED.includes(property)) this.strange.add(drawn);
			} else if (value.length > MAX_VALUE) {
				const short =
					property === 'transform' ? shortTransform(this.context.writer, value) : undefined;
				if (short) own[property] = short;
				else this.report(element);
				this.strange.add(drawn);
			} else if (COLORS.has(property)) own[property] = this.#paint(value);
			else {
				const share = property.endsWith('opacity') ? percent(value) : undefined;
				own[property] = share === undefined ? value : `${share}`;
			}
		};
		for (const property of PROPERTIES) take(property, element.getAttribute(property) ?? '');
		const like = { name: element.localName.toLowerCase(), attrs, children: [] };
		for (const [property, value] of sheetDeclarations(this.context.sheet, like))
			take(property, value);
		const inline = parseDeclarations(element.getAttribute('style') ?? undefined);
		for (const [property, value] of inline)
			take(property, value.replace(/(?<!\s)\s*!important\s*$/i, ''));
		if (masks) own.mask = 'unread';
		return own;
	}

	/** A colour the writer reads: one that cannot be read is drawn black and reported. */
	#paint(value: string): string {
		// The colour after a reference is for one that cannot be followed.
		const reference = /^url\([^)]{0,512}\)/i.exec(value);
		if (reference) return reference[0];
		if (/^(?:none|currentcolor)$/i.test(value)) return value;
		try {
			const color = this.context.writer.parseColor(value);
			if (!color || Object.values(color).every(Number.isFinite)) return value;
		} catch {
			const color = cssColor(value);
			if (color) return `#${color}`;
			const name = value.toLowerCase();
			if (Object.hasOwn(DRAWING_PRESET_COLORS, name)) return DRAWING_PRESET_COLORS[name]!;
		}
		this.context.simplified = true;
		return UNREADABLE;
	}
}

/** Whether what is drawn with `values` has a colour that cannot be read. */
export const unreadable = (values: Properties) =>
	['fill', 'stroke'].some((paint) => {
		const value = /^currentcolor$/i.test(values[paint] ?? '') ? values.color : values[paint];
		return value === UNREADABLE;
	});

/** A `font-size` in pixels against the parent's. */
export function fontSize(value: string, size: number): string {
	const share = /^(\d{1,6}(?:\.\d{1,6})?)%$/.exec(value);
	return share ? `${(size * Number(share[1])) / 100}` : pixels(value, size);
}

export const unreadableStop = (own: Properties) => own['stop-color'] === UNREADABLE;
