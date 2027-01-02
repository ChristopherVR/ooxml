/**
 * An effect graph (the steps of an `a:effectDag`, `EffectPaintGraph` of the core) as one SVG
 * `<filter>`. The plan checks its references, numbers and work, since a graph can come from a file
 * or from a co-author; no text of it reaches the markup.
 *
 * @module render/effect-graph-filter
 */
import type { EffectPaintGraph } from 'ooxml-core/pptx';
import { planEffectGraph } from 'ooxml-core/pptx/editor/render/effect-graph-plan';
import { grownSilhouetteMarkup } from 'ooxml-core/pptx/editor/render/silhouette-filter';

import { escapeSvgAttr } from './svg-attr-escape';

const MODES = new Map([
	['mult', 'multiply'],
	['screen', 'screen'],
	['darken', 'darken'],
	['lighten', 'lighten'],
]);

const text = (value: number): string => String(Math.round(value * 1e4) / 1e4);
const name = (index: number): string => (index === 0 ? 'SourceGraphic' : `g${index}`);

/** The `<filter>` of `graph` for an element of this size; `undefined` if it cannot be painted. */
export function buildEffectGraphFilterMarkup(
	filterId: string,
	graph: EffectPaintGraph,
	box: { width: number; height: number; rotation?: number | undefined },
): string | undefined {
	const plan = planEffectGraph(graph, box);
	if (!plan) return undefined;
	const parts = plan.steps.map((step, index) => {
		const own = name(index);
		const result = `result="${own}"`;
		switch (step.kind) {
			case 'source':
				return '';
			case 'composite':
				return compositeMarkup(step.layers, own);
			case 'grow':
				return step.radius < 0
					? `<feMorphology in="${name(step.input)}" operator="erode" radius="${text(-step.radius)}" ${result}/>`
					: grownSilhouetteMarkup(name(step.input), step.radius, own, own);
			case 'matrix':
				return `<feColorMatrix in="${name(step.input)}" type="matrix" values="${step.values.map(text).join(' ')}" ${result}/>`;
			case 'offset':
				return `<feOffset in="${name(step.input)}" dx="${text(step.dx)}" dy="${text(step.dy)}" ${result}/>`;
			case 'blur':
				return `<feGaussianBlur in="${name(step.input)}" stdDeviation="${text(step.deviation)}" ${result}/>`;
			case 'mask':
				return `<feComposite in="${name(step.input)}" in2="${name(step.mask)}" operator="in" ${result}/>`;
		}
	});
	// The last primitive is what the filter paints.
	if (plan.output !== plan.steps.length - 1 || plan.output === 0) {
		parts.push(`<feMerge><feMergeNode in="${name(plan.output)}"/></feMerge>`);
	}
	const { x, y, width, height } = plan.region;
	return `<filter id="${escapeSvgAttr(filterId)}" filterUnits="userSpaceOnUse" x="${x}" y="${y}" width="${text(width)}" height="${text(height)}" color-interpolation-filters="sRGB">${parts.join('')}</filter>`;
}

/** Layers from the bottom up; runs without a blend mode are merged at once. */
function compositeMarkup(
	layers: readonly { image: number; blend?: string }[],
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
