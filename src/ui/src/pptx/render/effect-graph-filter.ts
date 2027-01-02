/**
 * An effect graph (the steps of an `a:effectDag`, `EffectPaintGraph` of the core) as one SVG
 * `<filter>`. A graph can come from a file or from a co-author, so its references, numbers and
 * size are checked here and no text of it reaches the markup.
 *
 * @module render/effect-graph-filter
 */
import type { EffectPaintGraph } from 'ooxml-core/pptx';
import { grownSilhouetteMarkup } from 'ooxml-core/pptx/editor/render/silhouette-filter';

import { escapeSvgAttr } from './svg-attr-escape';

const MAX_STEPS = 400;
/** Filter primitives and merged images of one graph. */
const MAX_WORK = 1000;
/** What growing a silhouette costs in them. */
const GROW_WORK = 72;
/** How far the picture can reach past the element, in pixels: about the width of a slide. */
const MAX_REACH = 1280;
/** Room for outlines and for text and group members that lie outside the element. */
const OWN_REACH = 100;

const MODES = new Map([
	['mult', 'multiply'],
	['screen', 'screen'],
	['darken', 'darken'],
	['lighten', 'lighten'],
]);

const within = (value: number | undefined, limit: number): number =>
	typeof value === 'number' && Number.isFinite(value)
		? Math.min(limit, Math.max(-limit, value))
		: 0;
const text = (value: number): string => String(Math.round(value * 1e4) / 1e4);

/** The `<filter>` that paints `graph` over an element of this size; `undefined` if it is malformed. */
export function buildEffectGraphFilterMarkup(
	filterId: string,
	{ steps, output }: EffectPaintGraph,
	box: { width: number; height: number; rotation?: number | undefined },
): string | undefined {
	if (!Array.isArray(steps) || steps.length > MAX_STEPS || steps[0]?.kind !== 'source') {
		return undefined;
	}
	/** How far the image of each step reaches past the element. */
	const reach = [OWN_REACH];
	const parts: string[] = [];
	let work = 0;
	const name = (index: number) => (index === 0 ? 'SourceGraphic' : `g${index}`);
	const exists = (index: number) => Number.isInteger(index) && index >= 0 && index < reach.length;
	for (const [index, step] of steps.slice(1).entries()) {
		const own = name(index + 1);
		if (
			!step ||
			step.kind === 'source' ||
			(step.kind === 'composite' && !Array.isArray(step.layers))
		) {
			return undefined;
		}
		const used =
			step.kind === 'composite'
				? step.layers.map((layer) => layer?.image)
				: step.kind === 'mask'
					? [step.input, step.mask]
					: [step.input];
		const [first] = used;
		work += step.kind === 'grow' ? GROW_WORK : used.length;
		if (first === undefined || work > MAX_WORK || !used.every(exists)) {
			return undefined;
		}
		const from = `in="${name(first)}"`;
		const result = `result="${own}"`;
		let extra = 0;
		switch (step.kind) {
			case 'matrix':
				if (!Array.isArray(step.values) || step.values.length !== 20) {
					return undefined;
				}
				parts.push(
					`<feColorMatrix ${from} type="matrix" values="${step.values.map((value) => text(within(value, 1e4))).join(' ')}" ${result}/>`,
				);
				break;
			case 'offset': {
				const turn = step.onSlide ? (within(box.rotation, 3600) * Math.PI) / 180 : 0;
				const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
				const x = within(step.x, MAX_REACH) + within(step.relativeX, 100) * box.width;
				const y = within(step.y, MAX_REACH) + within(step.relativeY, 100) * box.height;
				const dx = within(x * cos + y * sin, MAX_REACH);
				const dy = within(y * cos - x * sin, MAX_REACH);
				extra = Math.max(Math.abs(dx), Math.abs(dy));
				parts.push(`<feOffset ${from} dx="${text(dx)}" dy="${text(dy)}" ${result}/>`);
				break;
			}
			case 'blur': {
				const deviation = Math.max(0, within(step.deviation, MAX_REACH / 3));
				extra = 3 * deviation;
				parts.push(`<feGaussianBlur ${from} stdDeviation="${text(deviation)}" ${result}/>`);
				break;
			}
			case 'grow': {
				const radius = within(step.radius, MAX_REACH);
				extra = Math.max(0, radius);
				parts.push(
					radius < 0
						? `<feMorphology ${from} operator="erode" radius="${text(-radius)}" ${result}/>`
						: grownSilhouetteMarkup(name(first), radius, own, own),
				);
				break;
			}
			case 'mask':
				parts.push(`<feComposite ${from} in2="${name(step.mask)}" operator="in" ${result}/>`);
				break;
			case 'composite':
				parts.push(compositeMarkup(step.layers, name, own));
				break;
			default:
				return undefined;
		}
		reach.push(Math.max(...used.map((input) => reach[input] ?? 0)) + extra);
	}
	if (!exists(output)) {
		return undefined;
	}
	// The last primitive is what the filter paints.
	if (output !== steps.length - 1 || output === 0) {
		parts.push(`<feMerge><feMergeNode in="${name(output)}"/></feMerge>`);
	}
	const pad = Math.ceil(Math.min(MAX_REACH, Math.max(...reach)));
	const size = (length: number) => text(Math.max(1, length) + 2 * pad);
	return `<filter id="${escapeSvgAttr(filterId)}" filterUnits="userSpaceOnUse" x="${-pad}" y="${-pad}" width="${size(box.width)}" height="${size(box.height)}" color-interpolation-filters="sRGB">${parts.join('')}</filter>`;
}

/** Layers from the bottom up; runs without a blend mode are merged at once. */
function compositeMarkup(
	layers: readonly { image: number; blend?: string }[],
	name: (index: number) => string,
	result: string,
): string {
	const parts: string[] = [];
	let merged: string[] = [];
	const merge = (out: string) => {
		const nodes = merged.map((image) => `<feMergeNode in="${image}"/>`).join('');
		parts.push(`<feMerge result="${out}">${nodes}</feMerge>`);
		merged = [out];
	};
	for (const [index, { image, blend }] of layers.entries()) {
		const mode = MODES.get(blend ?? '');
		if (!mode || merged.length === 0) {
			merged.push(name(image));
			continue;
		}
		if (merged.length > 1) {
			merge(`${result}m${index}`);
		}
		const out = `${result}b${index}`;
		parts.push(`<feBlend in="${name(image)}" in2="${merged[0]}" mode="${mode}" result="${out}"/>`);
		merged = [out];
	}
	merge(result);
	return parts.join('');
}
