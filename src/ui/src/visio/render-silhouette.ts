import type { VisioMatrix } from 'ooxml-core/visio';
import {
	composeVisioTransform,
	COPY_RING,
	cutVisioPath,
	invertVisioTransform,
	moveVisioPath,
	padVisioBox,
	readVisioTransform,
	visioBoxPath,
	visioPathBox,
	VISIO_IDENTITY_TRANSFORM,
	type VisioBox,
	MAX_CUTS,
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
	/** Of a text: its lines as wide and as high as they are laid out, y down. */
	block?: VisioBox;
	/** The outline of the back of a solid, which casts its shadow and glows instead of the front. */
	rear?: (() => string | undefined) | undefined;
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

/** What was said about a drawn node. */
export const noted = (node: Element): DrawnNote | undefined => notes.get(node);

/**
 * What the copies and wide lines around text and pictures may cost one silhouette, in the units of
 * `effect-budget.ts`. Past this they glow around their frames. A browser widens letters one by one,
 * a hundred times slower than an outline.
 */
const MAX_DETAIL = 2000;
/** The cost of a letter in a line an inch wide; measured from 18 to 180 pt. */
const LETTER = 12.5;
/** A picture of more nodes than this (a chart, a drawing of vectors) glows around its frame. */
const MAX_COPY_RING_NODES = 60;
/** Longer path data, and all once a page has `MAX_CUTS` of what was cut, is clipped instead. */
const MAX_CUT = 20_000;
const NOT_DRAWN =
	'title,desc,defs,[data-text-hit],[data-picture-hit],[data-solid],[data-bevel]:not([data-bevel-picture]),[data-geometry="mark"]';

interface ReflectionEnd {
	band: VisioBox;
	world: VisioMatrix;
	spread: number;
	outer: ReflectionEnd | undefined;
	/** For what cannot be cut there, once there is some. */
	clipped?: SVGGElement;
}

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
	/** Where the reflections being looked at have faded out, the innermost first. */
	#end?: ReflectionEnd | undefined;
	constructor(
		private readonly context: { defs: SVGDefsElement; static: boolean; cut: number },
		/** Nodes to look at before giving up. */
		private readonly room: number,
		skipped: readonly Element[],
	) {
		this.#skipped = new Set(skipped);
	}
	add(node: Element, spread: number, within: VisioMatrix = [1, 0, 0, 1, 0, 0]): void {
		if (this.#skipped.has(node) || node.matches(NOT_DRAWN) || ++this.nodes > this.room) return;
		const { reach = 0, repeats, width = 0, band, frame, surrounds = [] } = notes.get(node) ?? {};
		for (const inner of surrounds) this.#skipped.add(inner);
		const world = composeVisioTransform(within, readVisioTransform(node.getAttribute('transform')));
		const wider = spread + (reach + width / 2) * scale(world);
		const outer = this.#end;
		if (band) this.#end = { band, world, spread, outer };
		if (repeats) this.add(repeats, wider, world);
		else if (node.localName === 'text') this.#text(node, wider, world);
		else if (frame) this.#picture(node, frame(), wider, world);
		else if (node.localName === 'path' || node.localName === 'rect')
			this.#outline(node, wider, world);
		else for (const child of node.children) this.add(child, wider, world);
		this.#end = outer;
	}
	/** Where to put what is seen as far as `end` only. */
	#within(end: ReflectionEnd | undefined): SVGGElement {
		if (!end) return this.outline;
		if (!end.clipped) {
			const clip = append(this.context.defs, 'clipPath', { id: uniqueId('visio-glow-clip') });
			append(clip, 'path', {
				d: visioBoxPath(padVisioBox(end.band, end.spread / scale(end.world))),
				transform: matrix(end.world),
			});
			end.clipped = append(this.#within(end.outer), 'g', { 'clip-path': `url(#${clip.id})` });
		}
		return end.clipped;
	}
	#outline(node: Element, spread: number, world: VisioMatrix): void {
		const { fills, arrows = [], rear } = notes.get(node) ?? {};
		const side = (name: string) => Number(node.getAttribute(name)) || 0;
		const d =
			fills ??
			rear?.() ??
			node.getAttribute('d') ??
			visioBoxPath([side('x'), side('y'), side('x') + side('width'), side('y') + side('height')]);
		if (!d) return;
		const path = svgElement('path');
		for (const { name, value } of node.attributes)
			if (/^(fill|stroke)/.test(name)) path.setAttribute(name, value);
		if (fills) setAttributes(path, { fill: '#000', 'fill-rule': 'evenodd' });
		// A member turned in 3-D is squeezed, and its glow is not.
		const [a, b, c, e] = world;
		const even = Math.abs(a * c + b * e) + Math.abs(a * a + b * b - c * c - e * e) < 1e-6;
		const unit = scale(world);
		const filled = path.getAttribute('fill') !== 'none' && !arrows.length && d.length < MAX_CUT;
		const cut = filled
			? this.#cut(d, world, spread + (side('stroke-width') * unit) / 2)
			: undefined;
		if (cut === '') return;
		const local = even && !cut;
		setAttributes(
			path,
			local
				? { d }
				: { d: cut || moveVisioPath(d, world), 'stroke-width': side('stroke-width') * unit },
		);
		const wide = local ? spread / unit : spread;
		const drawn = { paths: [path], arrows: new Map([[path, arrows]]) };
		const outlines = glowOutlines(drawn, '#000', wide, this.context);
		if (outlines.length)
			append(
				cut ? this.outline : this.#within(this.#end),
				'g',
				local ? { transform: matrix(world) } : {},
			).append(...outlines);
	}
	/** The outline as far as its reflections are seen, for the glow to go round the corners there. */
	#cut(d: string, world: VisioMatrix, spread: number): string | undefined {
		if (!this.#end || this.context.cut > MAX_CUTS) return undefined;
		let path: string | undefined = d;
		let within = world;
		for (let end: ReflectionEnd | undefined = this.#end; end; end = end.outer) {
			const inverse = invertVisioTransform(end.world);
			if (!inverse) return undefined;
			const [, a, , b, , c] = inverse;
			// Its line and its blur are seen no further either, so they are taken off first.
			const more = (spread - end.spread) * Math.hypot(a, b);
			path = cutVisioPath(path, within, [a, b, c - end.band[1] - more]);
			if (path === undefined) return undefined;
			within = VISIO_IDENTITY_TRANSFORM;
		}
		this.context.cut += path.length;
		return path;
	}
	#text(node: Element, spread: number, world: VisioMatrix): void {
		const { frame } = notes.get(node) ?? {};
		if (!this.#affords(LETTER * node.textContent.length * (2 * spread) ** 2.5) && frame)
			return this.#frame(frame(), spread, world);
		const width = (2 * spread) / scale(world);
		const group = append(this.#within(this.#end), 'g', {
			transform: matrix(world),
			stroke: '#000',
			'stroke-width': width,
			'stroke-linejoin': 'round',
		});
		group.append(this.#copy(node));
		note(group, { repeats: node, width });
	}
	#picture(node: Element, frame: string, spread: number, world: VisioMatrix): void {
		const count = node.querySelectorAll('*').length;
		const [left, bottom, right, top] = visioPathBox(frame, world) ?? [0, 0, 0, 0];
		const each = node.querySelector('[filter]') ? 1 : 0.1;
		if (
			count > MAX_COPY_RING_NODES ||
			!this.#affords(COPY_RING.length * each * (right - left) * (top - bottom))
		)
			return this.#frame(frame, spread, world);
		this.nodes += count * COPY_RING.length;
		const radius = spread / scale(world);
		const group = append(this.#within(this.#end), 'g', {
			transform: matrix(world),
			'stroke-width': radius * 2,
		});
		group.dataset.frame = frame;
		for (const [x, y] of [[0, 0] as const, ...COPY_RING]) {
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
	#frame(d: string, spread: number, world: VisioMatrix): void {
		const path = svgElement('path');
		setAttributes(path, { d, fill: '#000' });
		this.#outline(path, spread, world);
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
