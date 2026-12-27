import type { VisioMatrix } from 'ooxml-core/visio';
import {
	composeVisioTransform,
	cutVisioPath,
	invertVisioTransform,
	moveVisioPath,
	padVisioBox,
	visioPathBox,
	type VisioBox,
} from 'ooxml-core/visio/ui';
import type { ArrowGlyph } from './arrowheads';
import { append, glowOutlines, scale, setAttributes } from './render-effects';
import { matrix, svgElement, uniqueId } from './render-svg';

/** What a drawn node looks like beyond its attributes, for the glow of a group around it. */
export interface DrawnNote {
	arrows?: readonly ArrowGlyph[];
	/** How far its blur is seen, in its own units: Visio lets the faintest paint glow in full. */
	reach?: number;
	/** What it shows again, with a line of `width` around it. */
	repeats?: Element;
	width?: number;
	/** Where a picture or lines of text are, as path data. */
	frame?: () => string;
	/** The outline that clipped repeats of a pattern fill; empty for all but one of them. */
	fills?: string;
	/** Where the mask of a reflection lets it show. */
	band?: VisioBox;
	/** Of a glow: what it surrounds, which therefore adds nothing to a glow around both. */
	surrounds?: readonly Element[];
}
const notes = new WeakMap<Element, DrawnNote>();
export function note<E extends Element>(node: E, more: DrawnNote): E {
	notes.set(node, { ...notes.get(node), ...more });
	return node;
}

/** Where copies of a picture lie around it, in shares of the width added on every side. */
const RING = [12, 5].flatMap((count, inner) =>
	Array.from({ length: count }, (_, index) => {
		const angle = (index * 2 * Math.PI) / count;
		return [Math.cos(angle) / (inner + 1), Math.sin(angle) / (inner + 1)] as const;
	}),
);
/**
 * What the copies and wide lines around text and pictures may cost one silhouette, in the units of
 * `render-budget.ts`. Past this they glow around their frames. A browser widens letters one by one,
 * a hundred times slower than an outline.
 */
const MAX_DETAIL = 2000;
/** The cost of a letter in a line an inch wide; measured from 18 to 180 pt. */
const LETTER = 12.5;
/** A picture of more nodes than this (a chart, a drawing of vectors) glows around its frame. */
const MAX_RING_NODES = 60;
/** Longer path data is not cut where a reflection ends, but clipped. */
const MAX_CUT = 20_000;
const NOT_DRAWN = 'title,desc,defs,[data-text-hit],[data-bevel],[data-geometry="mark"]';

/** The transform of a node as the renderer writes it. */
function transformOf(node: Element): VisioMatrix {
	let result: VisioMatrix = [1, 0, 0, 1, 0, 0];
	for (const [, name, values] of node.getAttribute('transform')?.matchAll(/(\w+)\(([^)]*)\)/g) ??
		[]) {
		const [a = 0, b = 0, c = 0, d = 0, e = 0, f = 0] = values!.split(' ').map(Number);
		result = composeVisioTransform(
			result,
			name === 'matrix'
				? [a, b, c, d, e, f]
				: name === 'scale'
					? [a, 0, 0, b, 0, 0]
					: [1, 0, 0, 1, a, b],
		);
	}
	return result;
}
export const boxPath = ([left, bottom, right, top]: VisioBox) =>
	`M ${left} ${bottom} H ${right} V ${top} H ${left} Z`;

/**
 * The silhouette of what was drawn, wider by some distance on every side, as black outlines. A
 * browser widens a line far faster than a filter widens a picture of it, whatever the distance.
 * Text is repeated by reference with a line around it, and a picture by copies around it.
 */
export class Silhouette {
	readonly outline = svgElement('g');
	/** Nodes looked at. */
	nodes = 0;
	/** What its text and pictures cost beyond that. */
	detail = 0;
	#skipped: Set<Element>;
	/** Where the reflection being looked at has faded out: what is drawn above goes `into` a group. */
	#end?:
		| {
				line: readonly [number, number, number];
				spread: number;
				into: SVGGElement;
				clip: SVGClipPathElement;
		  }
		| undefined;
	constructor(
		private readonly context: { defs: SVGDefsElement; static: boolean },
		/** Nodes to look at before giving up. */
		private readonly room: number,
		skipped: readonly Element[],
	) {
		this.#skipped = new Set(skipped);
	}
	add(
		node: Element,
		spread: number,
		within: VisioMatrix = [1, 0, 0, 1, 0, 0],
		into: SVGGElement = this.outline,
	): void {
		if (this.#skipped.has(node) || node.matches(NOT_DRAWN) || ++this.nodes > this.room) return;
		const { reach = 0, repeats, width = 0, band, frame, surrounds = [] } = notes.get(node) ?? {};
		for (const inner of surrounds) this.#skipped.add(inner);
		const world = composeVisioTransform(within, transformOf(node));
		const wider = spread + (reach + width / 2) * scale(world);
		const end = this.#end;
		const target = band ? this.#clipped(band, spread, world, into) : into;
		if (repeats) this.add(repeats, wider, world, target);
		else if (node.localName === 'text') this.#text(node, wider, world, target);
		else if (frame) this.#picture(node, frame(), wider, world, target);
		else if (node.localName === 'path' || node.localName === 'rect')
			this.#outline(node, wider, world, target);
		else for (const child of node.children) this.add(child, wider, world, target);
		if (!band) return;
		if (!target.hasChildNodes()) {
			target.remove();
			this.#end?.clip.remove();
		}
		this.#end = end;
	}
	/** A group for what cannot be cut where the reflection ends, and a note of where that is. */
	#clipped(band: VisioBox, spread: number, world: VisioMatrix, into: SVGGElement): SVGGElement {
		const clip = append(this.context.defs, 'clipPath', { id: uniqueId('visio-glow-clip') });
		append(clip, 'path', {
			d: boxPath(padVisioBox(band, spread / scale(world))),
			transform: matrix(world),
		});
		const inverse = invertVisioTransform(world);
		this.#end = inverse && {
			line: [inverse[1], inverse[3], inverse[5] - band[1]],
			spread,
			into,
			clip,
		};
		return append(into, 'g', { 'clip-path': `url(#${clip.id})` });
	}
	#outline(node: Element, spread: number, world: VisioMatrix, into: SVGGElement): void {
		const { fills, arrows = [] } = notes.get(node) ?? {};
		const side = (name: string) => Number(node.getAttribute(name)) || 0;
		const d =
			fills ??
			node.getAttribute('d') ??
			boxPath([side('x'), side('y'), side('x') + side('width'), side('y') + side('height')]);
		if (!d) return;
		const path = svgElement('path');
		for (const { name, value } of node.attributes)
			if (/^(fill|stroke)/.test(name)) path.setAttribute(name, value);
		if (fills) path.setAttribute('fill', '#000');
		// A member turned in 3-D is squeezed, and its glow is not.
		const [a, b, c, e] = world;
		const even = Math.abs(a * c + b * e) + Math.abs(a * a + b * b - c * c - e * e) < 1e-6;
		const unit = scale(world);
		const filled = path.getAttribute('fill') !== 'none' && !arrows.length && d.length < MAX_CUT;
		const cut = filled && this.#cut(d, world, spread + (side('stroke-width') * unit) / 2);
		const local = even && !cut;
		setAttributes(
			path,
			local
				? { d }
				: { d: cut || moveVisioPath(d, world), 'stroke-width': side('stroke-width') * unit },
		);
		const outlines = glowOutlines([path], () => arrows, '#000', local ? spread / unit : spread);
		if (outlines.length)
			append(cut ? this.#end!.into : into, 'g', local ? { transform: matrix(world) } : {}).append(
				...outlines,
			);
	}
	/** The outline as far as its reflection is seen, for the glow to go round the corners there. */
	#cut(d: string, world: VisioMatrix, spread: number): string | undefined {
		if (!this.#end) return undefined;
		const [a, b, c] = this.#end.line;
		// Its line and its blur are seen no further either, so they are taken off first.
		const more = (spread - this.#end.spread) * Math.hypot(a, b);
		return cutVisioPath(d, world, [a, b, c - more])?.trim();
	}
	#text(node: Element, spread: number, world: VisioMatrix, into: SVGGElement): void {
		const { frame } = notes.get(node) ?? {};
		if (!this.#affords(LETTER * node.textContent.length * (2 * spread) ** 2.5) && frame)
			return this.#frame(frame(), spread, world, into);
		const width = (2 * spread) / scale(world);
		const group = append(into, 'g', {
			transform: matrix(world),
			stroke: '#000',
			'stroke-width': width,
			'stroke-linejoin': 'round',
		});
		group.append(this.#copy(node));
		note(group, { repeats: node, width });
	}
	#picture(
		node: Element,
		frame: string,
		spread: number,
		world: VisioMatrix,
		into: SVGGElement,
	): void {
		const count = node.querySelectorAll('*').length;
		const [left, bottom, right, top] = visioPathBox(frame, world) ?? [0, 0, 0, 0];
		const each = node.querySelector('[filter]') ? 1 : 0.1;
		if (
			count > MAX_RING_NODES ||
			!this.#affords(RING.length * each * (right - left) * (top - bottom))
		)
			return this.#frame(frame, spread, world, into);
		this.nodes += count * RING.length;
		const radius = spread / scale(world);
		const group = append(into, 'g', { transform: matrix(world), 'stroke-width': radius * 2 });
		group.dataset.frame = frame;
		for (const [x, y] of [[0, 0] as const, ...RING]) {
			const copy = this.#copy(node);
			setAttributes(copy, { x: x * radius, y: y * radius });
			group.append(copy);
		}
		note(group, { repeats: node, width: radius * 2 });
	}
	#affords(cost: number): boolean {
		if (this.detail + cost > MAX_DETAIL) return false;
		this.detail += cost;
		return true;
	}
	#frame(d: string, spread: number, world: VisioMatrix, into: SVGGElement): void {
		const path = svgElement('path');
		setAttributes(path, { d, fill: '#000' });
		this.#outline(path, spread, world, into);
	}
	#copy(node: Element): SVGUseElement {
		node.id ||= uniqueId('visio-drawn');
		return repeat(node.id, this.context.static);
	}
}

/** Shows a drawn node again, so that its text is in the page once. */
export function repeat(id: string, portable: boolean): SVGUseElement {
	const use = svgElement('use');
	if (portable) use.setAttributeNS('http://www.w3.org/1999/xlink', 'xlink:href', `#${id}`);
	else use.setAttribute('href', `#${id}`);
	return use;
}
