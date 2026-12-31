/**
 * Writes what most shapes and texts of a page have in common once, on the group around them, and
 * leaves out what an element inherits or what does not matter to it. Visio does this with classes in a
 * style sheet, which would also reach the other drawings of a document.
 */
type Values = Record<string, string>;
const XLINK = 'http://www.w3.org/1999/xlink';

/** Inherited attributes that shapes and texts are painted by, with what they are when nothing says so. */
const PAINT: Values = {
	fill: '#000000',
	'fill-opacity': '1',
	'fill-rule': 'nonzero',
	stroke: 'none',
	'stroke-width': '1',
	'stroke-opacity': '1',
	'stroke-linejoin': 'miter',
	'stroke-linecap': 'butt',
	'stroke-miterlimit': '4',
};
const FONT: Values = {
	'font-family': '',
	'font-size': '',
	'font-weight': 'normal',
	'font-style': 'normal',
	'text-anchor': 'start',
	direction: 'ltr',
};
/** Inherited properties that texts have in their `style`. */
const STYLE: Values = {
	'font-kerning': 'auto',
	'font-variant-ligatures': 'normal',
};
const ALL: Values = { ...PAINT, ...FONT, ...STYLE };
const TEXT = Object.keys(ALL).filter((name) => name !== 'fill-rule');
const SHAPES = new Set(['path', 'rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon']);

/** Moves the common attributes of what is below `root` to `root`. What is drawn stays the same. */
export function shareAttributes(root: SVGElement): void {
	const uses = new Map<string, Map<string, number>>();
	visit(root, ALL, (element, values) => {
		for (const name of relevant(element, values)) {
			const counts = uses.get(name) ?? new Map<string, number>();
			uses.set(name, counts.set(values[name]!, (counts.get(values[name]!) ?? 0) + 1));
		}
	});
	const { copied, changed } = copies(root.ownerSVGElement ?? root);
	const shared: Values = {};
	for (const [name, counts] of uses) {
		const best = commonest(name, counts);
		// An element without a font has none to write either.
		if (best !== ALL[name] && !counts.has('') && !changed.has(name)) shared[name] = best;
	}
	// The values are read before any of them changes, as an element asks its parents for them.
	const work: { element: Element; values: Values }[] = [];
	visit(root, ALL, (element, values) => work.push({ element, values }));
	const inherited = new Map<Element, Values>([[root, { ...ALL, ...shared }]]);
	for (const { element, values } of work) {
		if (element === root) continue;
		const above = inherited.get(element.parentElement!)!;
		// A copy inherits from the place where it is used, so what is copied keeps all it needs.
		inherited.set(
			element,
			settle(element, values, above, copied.has(element.id) ? shared : undefined, changed),
		);
	}
	for (const [name, value] of Object.entries(shared))
		if (!(name in STYLE)) root.setAttribute(name, value);
	const style = Object.entries(shared).filter(([name]) => name in STYLE);
	if (style.length) root.setAttribute('style', declarations(new Map(style)));
}

/**
 * The ids of what is drawn again elsewhere, and the values that one of these copies inherits and the
 * original does not: the glow of a text is the text with a thick outline, which only the copy has.
 */
function copies(svg: Element): { copied: Set<string>; changed: Set<string> } {
	const copied = new Set<string>(),
		changed = new Set<string>();
	const links: [string, Values][] = [];
	const around = new Map<string, Values>();
	visit(svg, ALL, (element, values, outer) => {
		if (element.id) around.set(element.id, outer);
		if (element.localName !== 'use') return;
		const href = element.getAttribute('href') ?? element.getAttributeNS(XLINK, 'href') ?? '';
		copied.add(href.slice(1));
		links.push([href.slice(1), values]);
	});
	for (const [id, values] of links) {
		const original = around.get(id);
		if (original) for (const name in ALL) if (values[name] !== original[name]) changed.add(name);
	}
	// Nor is a copy with a line of its own drawn with what did not matter to an original without one.
	for (const name in PAINT) if (changed.has(name.split('-')[0]!)) changed.add(name);
	return { copied, changed };
}

/** Calls `see` with every element from `root` on and the values that hold for it, parents first. */
function visit(
	root: Element,
	above: Values,
	see: (element: Element, values: Values, outer: Values) => void,
): void {
	const stack: [Element, Values][] = [[root, above]];
	while (stack.length) {
		const [element, outer] = stack.pop()!;
		const own = ownValues(element);
		const values = own ? { ...outer, ...own } : outer;
		see(element, values, outer);
		if (element.localName !== 'foreignObject')
			for (let child = element.lastElementChild; child; child = child.previousElementSibling)
				stack.push([child, values]);
	}
}

function ownValues(element: Element): Values | undefined {
	let own: Values | undefined;
	for (const { name, value } of element.attributes)
		if (name in PAINT || name in FONT) (own ??= {})[name] = value;
		else if (name === 'style')
			for (const [property, set] of styleOf(element))
				if (property in STYLE) (own ??= {})[property] = set;
	return own;
}

function styleOf(element: Element): Map<string, string> {
	const parts = (element.getAttribute('style') ?? '')
		.split(';')
		.map((part) => part.split(/:(.*)/s));
	return new Map(parts.flatMap(([name, value]) => (value ? [[name!.trim(), value.trim()]] : [])));
}
const declarations = (style: ReadonlyMap<string, string>) =>
	[...style].map(([name, value]) => `${name}: ${value};`).join(' ');

/** The values that make a difference to what an element paints itself. */
function relevant(element: Element, values: Values): readonly string[] {
	const name = element.localName;
	// What these show inherits from them, but is not below them or is not SVG: it gets what it had.
	if (name === 'use') return Object.keys(PAINT);
	if (name === 'foreignObject') return Object.keys(ALL);
	const text = name === 'text' || name === 'tspan';
	if (!text && !SHAPES.has(name)) return [];
	// Words go by the element right around them, and only the direction also by those further out.
	if (text && ![...element.childNodes].some((node) => node.nodeType === 3)) return ['direction'];
	const filled = values.fill !== 'none',
		stroked = values.stroke !== 'none',
		// Arrowheads grow with the line, also with one that is not painted.
		ends = [...element.attributes].some((attribute) => attribute.name.startsWith('marker'));
	return (text ? TEXT : Object.keys(PAINT)).filter((key) => {
		if (key.startsWith('fill-')) return filled;
		if (key === 'stroke-width') return stroked || ends;
		if (key === 'stroke-miterlimit') return stroked && values['stroke-linejoin'] === 'miter';
		if (key.startsWith('stroke-')) return stroked;
		return true;
	});
}

/** The value that leaves the least to write on the elements that need another. */
function commonest(name: string, counts: ReadonlyMap<string, number>): string {
	let total = 0;
	for (const [value, count] of counts) total += count * (name.length + value.length + 4);
	let best = ALL[name]!,
		least = total - (counts.get(best) ?? 0) * (name.length + best.length + 4);
	for (const [value, count] of counts) {
		const rest = total - (count - 1) * (name.length + value.length + 4);
		if (rest < least) [best, least] = [value, rest];
	}
	return best;
}

/** Leaves on an element what it does not inherit from `above`, and returns what is inherited from it. */
function settle(
	element: Element,
	values: Values,
	above: Values,
	copied: Values | undefined,
	changed: ReadonlySet<string>,
): Values {
	const matters = new Set(relevant(element, values));
	const own = ownValues(element);
	// What a group or a text sets is for what is in it.
	const passes = !SHAPES.has(element.localName);
	let below = above;
	let style: Map<string, string> | undefined;
	for (const name in ALL) {
		const set = own !== undefined && name in own;
		const keeps =
			copied !== undefined &&
			(passes ? name in copied : matters.has(name) && (set || !changed.has(name)));
		const value = keeps && !set && passes ? above[name]! : values[name]!;
		const write = keeps || ((matters.has(name) || (passes && set)) && value !== above[name]);
		if (!write && !set) continue;
		if (name in STYLE) {
			style ??= styleOf(element);
			if (write) style.set(name, value);
			else style.delete(name);
		} else if (write) element.setAttribute(name, value);
		else element.removeAttribute(name);
		if (write && value !== above[name]) {
			if (below === above) below = { ...above };
			below[name] = value;
		}
	}
	// A browser does not let texts inherit this one, but only these spaces are lost without it.
	if (element.localName === 'text' && !/^\s|\s$|\s\s|[^\S ]/.test(element.textContent ?? '')) {
		style ??= styleOf(element);
		style.delete('white-space');
	}
	if (style?.size) element.setAttribute('style', declarations(style));
	else if (style) element.removeAttribute('style');
	return below;
}

/** Shortens `matrix(...)` where it only moves, and leaves out what does nothing. */
export function shortenTransforms(root: Element): void {
	for (const element of root.querySelectorAll('[transform]')) {
		const saved = element.getAttribute('transform')!;
		const short = saved
			.replace(/matrix\(1 0 0 1 (\S+) (\S+)\)/g, (_, x: string, y: string) =>
				x === '0' && y === '0' ? '' : `translate(${x} ${y})`,
			)
			.trim();
		if (!short) element.removeAttribute('transform');
		else if (short !== saved) element.setAttribute('transform', short);
	}
}
