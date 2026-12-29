import type { VisioMatrix, VisioShadow, VisioShape } from 'ooxml-core/visio';
import {
	castsWhole,
	isTurned,
	composeVisioTransform,
	invertVisioTransform,
	joinVisioBoxes,
	moveVisioBox,
	padVisioBox,
	placedShadow,
	shapedShadow,
	type VisioBox,
	admitEffect,
	effectArea,
	spentAgain,
	spentSoFar,
} from 'ooxml-core/visio/ui';
import {
	append,
	applyFilter,
	bounds,
	effectGroup,
	FILTER_UNITS,
	glowsWhole,
} from './render-effects';
import { note } from './render-silhouette';
import { matrix, safeColor, svgElement, uniqueId } from './render-svg';
import {
	castText,
	memberGlow,
	OMITTED,
	overspent,
	type Part,
	reaches,
	type ShadowContext,
	silhouettes,
} from './render-shadow-parts';

/**
 * All a group draws, in one colour: its own paths, its members' and the shadows and reflections of
 * those, with every text and picture.
 */
function groupSilhouettes(
	shape: VisioShape,
	world: VisioMatrix,
	color: string,
	context: ShadowContext,
	member: boolean,
	turned: boolean,
	ownShadow?: VisioShadow,
): Part {
	// Each member is visited for its shadow and for itself, so the visits double with every level.
	if (overspent(context, 1)) return { nodes: [] };
	const whole = silhouettes(shape, world, color, context, true, ownShadow);
	const members: SVGElement[] = [];
	for (const child of shape.children) {
		// Only what was drawn: hidden members have no entry.
		const drawn = context.drawn.get(child);
		if (!drawn) continue;
		const before = spentSoFar(context);
		const childWorld = composeVisioTransform(world, child.transform);
		const group = svgElement('g');
		group.setAttribute('transform', matrix(child.transform));
		const shadow = drawn.shown && child.style.shadow;
		if (shadow && !shadow.inner) {
			const cast = castShadow(child, childWorld, { ...shadow, color }, context, true, turned);
			if (cast) {
				group.append(cast.group);
				reaches(whole, cast.box);
			}
		}
		const inner = groupSilhouettes(
			child,
			childWorld,
			color,
			context,
			true,
			turned || (child.kind === 'group' && isTurned(child)),
		);
		group.append(...inner.nodes);
		reaches(whole, inner.box);
		if (!group.childNodes.length) continue;
		members.push(group);
		const { mirror } = drawn;
		// Its reflection casts a shadow as well, which mirrors all of the above.
		if (mirror && admitEffect(context, spentAgain(context, before, mirror.area), OMITTED)) {
			const cast = svgElement('g');
			cast.id = uniqueId('visio-drawn');
			cast.append(...group.childNodes);
			group.append(mirror.draw(cast), cast);
			reaches(whole, mirror.box);
		}
	}
	const text = castText(shape, world, context, true, turned);
	reaches(whole, text.box);
	whole.nodes.push(...members, ...text.nodes);
	const drawn = context.drawn.get(shape);
	if (!drawn?.glow || !glowsWhole(shape)) return whole;
	const halo = member ? memberGlow(context, drawn, color) : [drawn.glow.draw(color)];
	whole.nodes.unshift(...halo);
	if (halo.length && whole.box) whole.box = padVisioBox(whole.box, shape.style.glow?.size ?? 0);
	return whole;
}

/** Whether the text of a shape is in its own shadow: Visio leaves it out beside a fill, clear or not. */
export const castsText = ({ kind, style }: VisioShape): boolean =>
	kind !== 'group' && style.fill === 'none' && !style.fillGradient;

/**
 * The filter of a shadow over a box in the shape's own inches: it blurs, and gives texts and
 * pictures the colour. An inner shadow is what a copy of the shape, moved the other way and blurred,
 * leaves uncovered of it.
 */
function shadowFilter(
	{ defs }: ShadowContext,
	box: VisioBox,
	{ x, y, blur }: { x: number; y: number; blur: number },
	color: string | undefined,
	inner = false,
): SVGFilterElement {
	const filter = append(defs, 'filter', {
		id: uniqueId('visio-shadow'),
		'color-interpolation-filters': 'sRGB',
	});
	// User-space bounds keep blurred shadows of zero-height lines visible.
	bounds(filter, box, blur + Math.max(box[2] - box[0], box[3] - box[1]) * 0.05);
	const alpha = 'SourceAlpha';
	if (inner) append(filter, 'feOffset', { in: alpha, dx: -x, dy: -y });
	if (blur > 0) append(filter, 'feGaussianBlur', { stdDeviation: blur / 3 });
	if (!color) return filter;
	const last = filter.lastElementChild;
	last?.setAttribute('result', 'copy');
	append(filter, 'feFlood', { 'flood-color': color, result: 'color' });
	if (inner)
		append(filter, 'feComposite', { in: alpha, in2: 'copy', operator: 'out', result: 'rim' });
	append(filter, 'feComposite', {
		in: 'color',
		in2: inner ? 'rim' : last ? 'copy' : alpha,
		operator: 'in',
	});
	return filter;
}

/**
 * A shape's shadow: what it draws, in the shadow colour, scaled or slanted, offset in page space and
 * blurred. The shape group may be rotated or flipped, so the offset is mapped back through the
 * inverse of its world transform. Returns where on the page it falls, too.
 */
function castShadow(
	shape: VisioShape,
	world: VisioMatrix,
	shadow: VisioShadow,
	context: ShadowContext,
	inGroup = false,
	inTurned = false,
): { group: SVGGElement; box?: VisioBox | undefined } | undefined {
	if (shadow.opacity <= 0) return undefined;
	const at = context.drawn.get(shape)?.shadow ?? placedShadow(world, shadow);
	const back = invertVisioTransform(world);
	if (!at || !back) return undefined;
	const color = safeColor(shadow.color, '#000000');
	const { inner } = shadow;
	// Visio treats the text of a shape by itself, but a group as a whole.
	const whole = castsWhole(shape);
	const turned = inTurned || (whole && isTurned(shape));
	const parts = whole
		? [groupSilhouettes(shape, world, color, context, inGroup, turned, shadow)]
		: [
				silhouettes(shape, world, color, context, inGroup, shadow),
				...(castsText(shape) ? [castText(shape, world, context, inGroup, turned)] : []),
			];
	const group = effectGroup('shadow');
	let box: VisioBox | undefined;
	let copies = false;
	for (const part of parts) {
		if (!part.nodes.length) continue;
		const shaped = part.box && shapedShadow(world, shadow, part.box);
		const into =
			shaped || parts.length > 1
				? append(group, 'g', shaped ? { transform: matrix(shaped) } : {})
				: group;
		into.append(...part.nodes);
		if (!part.box) {
			if (inner) into.replaceChildren();
			continue;
		}
		let own = moveVisioBox(part.box, back);
		// The shadow of a group gives those of its members their colour.
		const repeats = inGroup ? [] : [...into.querySelectorAll('[data-cast]')];
		if (inner || (repeats.length && !at.blur)) {
			const area = effectArea(context, moveVisioBox(own, world), inner ? shadow.blur : 0);
			if (admitEffect(context, { area }, OMITTED)) {
				const painted = append(into, 'g', {});
				painted.append(...part.nodes);
				painted.dataset[inner ? 'inner' : 'recolor'] = '';
				applyFilter(painted, shadowFilter(context, own, inner ? at : NO_BLUR, color, inner));
			} else {
				for (const node of inner ? part.nodes : repeats) node.remove();
			}
		} else copies ||= repeats.length > 0;
		if (shaped) own = moveVisioBox(own, shaped);
		box = joinVisioBoxes(box, own);
	}
	// A turned group that draws nothing but flat text has no shadow.
	const shows = whole && turned ? 'path,use:not([data-flat-text])' : 'path,use';
	if (!group.querySelector(shows)) return undefined;
	group.setAttribute('opacity', String(shadow.opacity));
	if (inner) return { group };
	group.setAttribute('transform', `translate(${at.x} ${at.y})`);
	const onPage = box && moveVisioBox(box, world);
	if (at.blur > 0 && box) {
		applyFilter(group, shadowFilter(context, box, at, copies ? color : undefined));
		note(group, { reach: at.blur * 0.75 * FILTER_UNITS });
		context.shade += effectArea(context, onPage!, shadow.blur);
	}
	return {
		group,
		box:
			onPage &&
			padVisioBox(moveVisioBox(onPage, [1, 0, 0, 1, at.offsetX, at.offsetY]), shadow.blur),
	};
}
const NO_BLUR = { x: 0, y: 0, blur: 0 };

/** The shadow of a drawn shape, to go beneath it; that of a whole group needs its members drawn too. */
export const renderShadow = (
	shape: VisioShape,
	world: VisioMatrix,
	context: ShadowContext,
): SVGGElement | undefined =>
	shape.style.shadow && castShadow(shape, world, shape.style.shadow, context)?.group;
