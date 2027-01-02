import { describe, expect, it } from 'vitest';
import { shareAttributes, shortenTransforms } from './share-attributes';

const drawing = (content: string) =>
	new DOMParser().parseFromString(
		`<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"><defs><symbol id="s"><path d="M0 0"/></symbol></defs><g>${content}</g></svg>`,
		'image/svg+xml',
	).documentElement as unknown as SVGSVGElement;
const share = (content: string) => {
	const svg = drawing(content);
	const root = svg.querySelector('g')!;
	shareAttributes(root);
	return { svg, root, nodes: [...root.children] };
};
/** What holds for an element: its own attribute or that of the nearest element around it. */
const holds = (element: Element, name: string) =>
	element.closest(`[${name}]`)?.getAttribute(name) ?? undefined;

const line = 'stroke="#000000" stroke-width="0.01" stroke-linejoin="round" stroke-opacity="1"';

describe('attributes that shapes have in common', () => {
	it('stand once on the group, and what differs on the shape', () => {
		const { root, nodes } = share(
			`<path fill="#ff0000" fill-opacity="1" ${line}/>`.repeat(3) +
				`<path fill="#ff0000" fill-opacity="0.5" ${line.replace('0.01', '0.02')}/>`,
		);
		expect(root.getAttribute('fill')).toBe('#ff0000');
		expect(root.getAttribute('stroke-width')).toBe('0.01');
		// Nothing says so without them either.
		expect(root.hasAttribute('stroke-opacity')).toBe(false);
		expect(nodes[0]!.attributes).toHaveLength(0);
		expect([...nodes[3]!.attributes].map((item) => `${item.name}=${item.value}`).sort()).toEqual([
			'fill-opacity=0.5',
			'stroke-width=0.02',
		]);
	});

	it('do not reach a shape that had none', () => {
		const { nodes } = share(`<path fill="#ff0000" ${line}/>`.repeat(3) + '<path d="M0 0"/>');
		expect(holds(nodes[3]!, 'fill')).toBe('#000000');
		expect(holds(nodes[3]!, 'stroke')).toBe('none');
	});

	it('keep the width of a line without a color where it sizes an arrowhead', () => {
		const { nodes } = share(
			'<path fill="none" stroke="none" stroke-width="0.3" marker-end="url(#a)"/>' +
				'<path fill="none" stroke="none" stroke-width="0.3"/>',
		);
		expect(holds(nodes[0]!, 'stroke-width')).toBe('0.3');
		expect(nodes[1]!.hasAttribute('stroke-width')).toBe(false);
	});

	it('pass from a group to what is in it', () => {
		const { root } = share(
			`<path fill="#ff0000" ${line}/>`.repeat(5) +
				`<g fill="#00ff00" ${line}><path/><path fill="#ff0000"/></g>`,
		);
		const [first, second] = root.querySelectorAll('g g path');
		expect(holds(first!, 'fill')).toBe('#00ff00');
		expect(holds(second!, 'fill')).toBe('#ff0000');
	});

	it('leave what is copied from elsewhere, and what is copied, as they were', () => {
		const { svg, nodes } = share(
			`<path fill="#ff0000" ${line}/>`.repeat(5) +
				`<path id="p" fill="#ff0000" ${line}/><g id="q"><path fill="#ff0000" ${line}/></g>` +
				'<use xlink:href="#s"/><use xlink:href="#p"/><use xlink:href="#q"/>',
		);
		expect(svg.querySelector('symbol path')!.attributes).toHaveLength(1);
		expect(nodes[7]!.getAttribute('fill')).toBe('#000000');
		expect(nodes[7]!.getAttribute('stroke')).toBe('none');
		expect(nodes[5]!.getAttribute('fill')).toBe('#ff0000');
		expect(nodes[5]!.getAttribute('stroke-width')).toBe('0.01');
		expect(nodes[6]!.getAttribute('fill')).toBe('#ff0000');
	});

	it('do not stand in the way of a copy that is drawn with a line of its own', () => {
		const words = '<text id="t" fill="#ff0000"><tspan>a</tspan></text>';
		const { root, nodes } = share(
			`<path fill="#ff0000" ${line}/>`.repeat(5) +
				`${words}<g stroke="#00ff00" stroke-width="0.3"><use xlink:href="#t"/></g>`,
		);
		// The glow of a text: what the text says about its line would also hold for the copy.
		const text = nodes[5]!;
		expect(text.outerHTML).not.toContain('stroke');
		expect([...root.attributes].filter(({ name }) => name.startsWith('stroke'))).toEqual([]);
		expect(holds(nodes[0]!, 'stroke-width')).toBe('0.01');
	});
});

describe('texts', () => {
	const style = 'white-space: pre; font-kerning: none; font-variant-ligatures: none;';
	const text = (words: string, font = 'Calibri') =>
		`<text font-family="${font}" font-size="0.1" fill="#000000" style="${style}"><tspan x="0" y="0" direction="ltr" text-anchor="middle"><tspan font-family="${font}" font-size="0.1" fill="#000000" fill-opacity="1">${words}</tspan></tspan></text>`;

	it('share their font', () => {
		const { root, nodes } = share(text('a') + text('b') + text('c', 'Arial'));
		expect(root.getAttribute('font-family')).toBe('Calibri');
		expect(root.getAttribute('style')).toBe('font-kerning: none; font-variant-ligatures: none;');
		expect(new XMLSerializer().serializeToString(nodes[0]!)).toMatch(
			/^<text[^>]*?><tspan x="0" y="0"><tspan>a<\/tspan><\/tspan><\/text>$/,
		);
		expect(nodes[2]!.getAttribute('font-family')).toBe('Arial');
		expect(nodes[2]!.querySelector('[font-family]')).toBeNull();
	});

	it('keep the spaces that are lost otherwise', () => {
		const { nodes } = share(text('a b') + text('a  b') + text(' a') + text('a\tb'));
		const kept = nodes.map(
			(node) => node.getAttribute('style')?.includes('white-space: pre') ?? false,
		);
		expect(kept).toEqual([false, true, true, true]);
	});

	it('share no font where one has none', () => {
		const { root } = share(text('a') + text('b') + '<text>c</text>');
		expect(root.hasAttribute('font-family')).toBe(false);
	});
});

it('writes a move as one and nothing for a transform that does nothing', () => {
	const svg = drawing(
		'<g transform="matrix(1 0 0 1 2.5 -3)"/><g transform="matrix(1 0 0 1 0 0) translate(0 2) scale(1 -1)"/>' +
			'<g transform="matrix(1 0 0 1 0 0)"/><g transform="matrix(0 1 -1 0 2 3)"/>',
	);
	shortenTransforms(svg);
	expect([...svg.querySelectorAll('g g')].map((node) => node.getAttribute('transform'))).toEqual([
		'translate(2.5 -3)',
		'translate(0 2) scale(1 -1)',
		null,
		'matrix(0 1 -1 0 2 3)',
	]);
});
