/**
 * `composite` algorithm (ECMA-376 Part 1, 21.4.2.x): every child is placed by
 * its own `l`/`t`/`r`/`b`/`w`/`h`/`ctrX`/`ctrY` values (plus the `*Off`
 * offsets), relative to the composite's top-left corner. A dimension no
 * constraint fixes defaults to the composite's own; an unset position
 * defaults to the origin.
 */

import { compositeRatio } from './composite-ratio';
import type { Box, EngineNode } from './engine-node';
import { evaluateWithReference } from './layout-driver';
import { applySelfSizeConstraints, preferredSize } from './preferred-size';

function resolveAxis(
	values: Map<string, number>,
	size: number,
	near: string,
	far: string,
	center: string,
): number {
	const start = values.get(near);
	if (start !== undefined) {
		return start;
	}
	const end = values.get(far);
	if (end !== undefined) {
		return end - size;
	}
	const mid = values.get(center);
	if (mid !== undefined) {
		return mid - size / 2;
	}
	return 0;
}

function resolveSize(
	values: Map<string, number>,
	preferred: number,
	hasOwn: boolean,
	near: string,
	far: string,
	center: string,
): number {
	if (hasOwn) {
		return preferred;
	}
	const start = values.get(near);
	const end = values.get(far);
	if (start !== undefined && end !== undefined) {
		return end - start;
	}
	const mid = values.get(center);
	if (mid !== undefined && start !== undefined) {
		return (mid - start) * 2;
	}
	if (mid !== undefined && end !== undefined) {
		return (end - mid) * 2;
	}
	return preferred;
}

/** Place every child relative to `box`'s top-left corner. */
export function compositeChildBoxes(node: EngineNode, box: Box): void {
	for (const child of node.children) {
		const hasW = child.values.has('w');
		const hasH = child.values.has('h');
		const preferred = preferredSize(child, { w: box.w, h: box.h });
		const values = child.values;
		const w =
			resolveSize(values, preferred.w, hasW || values.has('w'), 'l', 'r', 'ctrX') +
			(values.get('wOff') ?? 0);
		const h =
			resolveSize(values, preferred.h, hasH || values.has('h'), 't', 'b', 'ctrY') +
			(values.get('hOff') ?? 0);
		const l =
			resolveAxis(values, w, 'l', 'r', 'ctrX') +
			(values.get('lOff') ?? 0) +
			(values.get('ctrXOff') ?? 0);
		const t =
			resolveAxis(values, h, 't', 'b', 'ctrY') +
			(values.get('tOff') ?? 0) +
			(values.get('ctrYOff') ?? 0);
		child.box = { x: box.x + l, y: box.y + t, w, h };
	}
}

function alignStart(free: number, align: string | undefined, start: string, end: string): number {
	if (align === start) {
		return 0;
	}
	if (align === end) {
		return free;
	}
	return free / 2;
}

/**
 * The composite's working box: the whole node, or, with an `ar` (aspect
 * ratio, width / height) parameter, the largest box of that aspect that fits,
 * aligned by `horzAlign`/`vertAlign` (centred by default).
 */
export function compositeFrame(node: EngineNode, box: Box): Box {
	const ratio = compositeRatio(node);
	if (ratio === undefined || box.w <= 0 || box.h <= 0) {
		return box;
	}
	const w = Math.min(box.w, box.h * ratio);
	const h = w / ratio;
	return {
		x: box.x + alignStart(box.w - w, node.alg.params.horzAlign, 'l', 'r'),
		y: box.y + alignStart(box.h - h, node.alg.params.vertAlign, 't', 'b'),
		w,
		h,
	};
}

export function arrangeComposite(node: EngineNode): void {
	const box = node.box;
	if (!box) {
		return;
	}
	const frame = compositeFrame(node, box);
	if (frame !== box) {
		evaluateWithReference(node, frame.w, frame.h);
	}
	if (learnBounds(node)) {
		evaluateWithReference(node, frame.w, frame.h);
	}
	placeChildren(node, frame);
	if (!node.parent) {
		shrinkToFrame(node, frame);
	}
	alignChildren(node, frame);
}

/**
 * Place the children, twice where one is bounded by the size of another that no constraint gives:
 * that size is only known once it is placed ("Circular Picture Callout"'s `w gte 2 x h`).
 */
function placeChildren(node: EngineNode, frame: Box): void {
	compositeChildBoxes(node, frame);
	const bounded = node.constraints.some(
		({ for: target, op, refFor, refType }) =>
			target !== 'self' &&
			(op === 'gte' || op === 'lte') &&
			refFor === 'ch' &&
			(refType === 'w' || refType === 'h'),
	);
	if (bounded) {
		evaluateWithReference(node, frame.w, frame.h);
		compositeChildBoxes(node, frame);
	}
}

/** Read the children's own size bounds, which a sibling placed after one depends on. */
function learnBounds(node: EngineNode): boolean {
	let learned = false;
	for (const child of node.children) {
		if (child.constraints.some((entry) => entry.for === 'self' && entry.op === 'lte')) {
			const before = child.maxValues.size;
			applySelfSizeConstraints(child);
			learned ||= child.maxValues.size > before;
		}
	}
	return learned;
}

const MAX_SHRINKS = 8;

/**
 * A whole diagram that comes out larger than its frame is laid out for a smaller one until it fits:
 * "Circular Picture Callout" asks for twice its height in width, and is cached 650 x 325pt in a
 * 650 x 400pt frame.
 */
function shrinkToFrame(node: EngineNode, frame: Box): void {
	let scale = 1;
	let last = Infinity;
	for (let i = 0; i < MAX_SHRINKS; i++) {
		const bounds = childBounds(node, drawsSomething);
		const over = bounds ? Math.max(bounds.w / frame.w, bounds.h / frame.h) : 0;
		if (!(over > 1.001) || !(over < last - 1e-6)) {
			return;
		}
		last = over;
		scale /= over;
		// The bounds follow the reference, so they are read again rather than kept from the full size.
		for (const child of node.children) {
			child.minValues.clear();
			child.maxValues.clear();
			delete child.box;
		}
		const [w, h] = [frame.w * scale, frame.h * scale];
		evaluateWithReference(node, w, h);
		if (learnBounds(node)) {
			evaluateWithReference(node, w, h);
		}
		placeChildren(node, { x: frame.x, y: frame.y, w, h });
	}
}

/** Not a spacer or an anchor point, which may lie anywhere, nor a connector, placed later. */
const drawsSomething = ({ alg, shape }: EngineNode): boolean =>
	alg.type !== 'conn' &&
	(alg.type !== 'sp' || Boolean(shape?.type && shape.type !== 'none' && !shape.hideGeom));

/** The upright box around `node`'s placed children, or those of them that `counts` takes. */
function childBounds(
	node: EngineNode,
	counts: (child: EngineNode) => boolean = () => true,
): Box | undefined {
	const boxes = node.children.flatMap((child) => (child.box && counts(child) ? [child.box] : []));
	if (boxes.length === 0) {
		return undefined;
	}
	const x = Math.min(...boxes.map((b) => b.x));
	const y = Math.min(...boxes.map((b) => b.y));
	return {
		x,
		y,
		w: Math.max(...boxes.map((b) => b.x + b.w)) - x,
		h: Math.max(...boxes.map((b) => b.y + b.h)) - y,
	};
}

/**
 * Align the children's bounding box inside the frame per `horzAlign`/
 * `vertAlign` (centred by default; `none` leaves the constraint positions).
 */
function alignChildren(node: EngineNode, frame: Box): void {
	const bounds = childBounds(node);
	if (!bounds) {
		return;
	}
	const horz = node.alg.params.horzAlign;
	const vert = node.alg.params.vertAlign;
	const dx =
		horz === 'none' ? 0 : frame.x + alignStart(frame.w - bounds.w, horz, 'l', 'r') - bounds.x;
	const dy =
		vert === 'none' ? 0 : frame.y + alignStart(frame.h - bounds.h, vert, 't', 'b') - bounds.y;
	if (Math.abs(dx) < 1e-9 && Math.abs(dy) < 1e-9) {
		return;
	}
	for (const { box } of node.children) {
		if (box) {
			box.x += dx;
			box.y += dy;
		}
	}
}
