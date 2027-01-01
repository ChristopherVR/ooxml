import {
	type VisioForeignVector,
	type VisioForeignVectorClipPath,
	type VisioForeignVectorNode,
	type VisioForeignVectorCommand,
	type VisioMatrix,
} from 'ooxml-core/visio';
import {
	composeVisioTransform,
	ForeignVectorBudget,
	visioForeignPen,
	type VisioLineContext,
} from 'ooxml-core/visio/ui';
import { uniqueId } from './render-svg';

const NS = 'http://www.w3.org/2000/svg';
const pathData = (commands: readonly VisioForeignVectorCommand[]) =>
	commands
		.map(({ command, values }) => `${command}${values.length ? ' ' + values.join(' ') : ''}`)
		.join(' ');
/** Render an independently validated inert scene. Never forwards source tags, IDs or attributes. */
export function renderForeignVector(
	source: unknown,
	owner: Document = document,
	budget = new ForeignVectorBudget(),
	/** The size it is drawn at, in inches, and what it is drawn for. */
	placed?: { width: number; height: number; context: VisioLineContext },
): SVGSVGElement {
	const scene: VisioForeignVector = budget.take(source).vector;
	const element = <K extends keyof SVGElementTagNameMap>(tag: K) => owner.createElementNS(NS, tag);
	const root = element('svg'),
		defs = element('defs'),
		prefix = `${uniqueId('visio-vector')}-`;
	root.setAttribute('viewBox', `0 0 ${scene.width} ${scene.height}`);
	root.setAttribute('width', String(scene.width));
	root.setAttribute('height', String(scene.height));
	root.setAttribute('preserveAspectRatio', 'none');
	root.setAttribute('overflow', 'hidden');
	const transform = (node: SVGElement, matrix: readonly number[]) =>
		node.setAttribute('transform', `matrix(${matrix.join(' ')})`);
	const clip = (node: SVGElement, index: number | undefined) => {
		if (index !== undefined) node.setAttribute('clip-path', `url(#${prefix}${index})`);
	};
	const clipPath = (item: VisioForeignVectorClipPath): SVGPathElement => {
		const path = element('path');
		path.setAttribute('d', pathData(item.commands));
		path.setAttribute('clip-rule', item.clipRule);
		transform(path, item.matrix);
		clip(path, item.clipIndex);
		return path;
	};
	scene.clips.forEach((item, index) => {
		const path = element('clipPath');
		path.id = `${prefix}${index}`;
		path.setAttribute('clipPathUnits', 'userSpaceOnUse');
		transform(path, item.matrix);
		clip(path, item.clipIndex);
		for (const child of item.items) path.append(clipPath(child));
		defs.append(path);
	});
	root.append(defs);
	const pens = new Map<string, SVGPathElement[]>();
	const draw = (item: VisioForeignVectorNode, parent: VisioMatrix): SVGElement => {
		const world = composeVisioTransform(parent, item.matrix);
		if (item.kind === 'group') {
			const group = element('g');
			transform(group, item.matrix);
			clip(group, item.clipIndex);
			for (const child of item.items) group.append(draw(child, world));
			return group;
		}
		const path = element('path'),
			paint = item.paint;
		path.setAttribute('d', pathData(item.commands));
		transform(path, item.matrix);
		clip(path, item.clipIndex);
		for (const [name, value] of [
			['fill', paint.fill],
			['stroke', paint.stroke],
			['fill-rule', paint.fillRule],
			['stroke-width', paint.strokeWidth],
			['stroke-miterlimit', paint.strokeMiterlimit],
			['stroke-linecap', paint.strokeLinecap],
			['stroke-linejoin', paint.strokeLinejoin],
			['opacity', paint.opacity],
			['fill-opacity', paint.fillOpacity],
			['stroke-opacity', paint.strokeOpacity],
		] as const)
			path.setAttribute(name, String(value));
		if (placed && paint.stroke !== 'none') {
			const pen = visioForeignPen(
				item.commands,
				world,
				paint.strokeWidth,
				placed.context,
				paint.hairline,
			);
			for (const name in pen.attributes) path.setAttribute(name, pen.attributes[name]!);
			if (pen.style && !pens.get(pen.style)?.push(path)) pens.set(pen.style, [path]);
		}
		return path;
	};
	const size: VisioMatrix = placed
		? [placed.width / scene.width, 0, 0, placed.height / scene.height, 0, 0]
		: [1, 0, 0, 1, 0, 0];
	for (const item of scene.items) root.append(draw(item, size));
	// Most lines of a picture are of one pen. They take its width from the root: a zoom then works it
	// out once, and not for each of thousands of lines.
	const [common] = [...pens].sort(([, a], [, b]) => b.length - a.length);
	if (common) root.style.cssText = common[0];
	for (const [style, paths] of pens)
		for (const path of paths)
			path.style.cssText = style === common?.[0] ? 'stroke-width: inherit' : style;
	return root;
}
