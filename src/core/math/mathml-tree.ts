/**
 * MathML as it comes from a web page or another program, read into a small bounded tree without a
 * DOM. The markup is untrusted: its length, elements and nesting are capped, and nothing in it
 * runs or is fetched.
 *
 * @module math/mathml-tree
 */
import { tokenizeHtml } from '../text/html-tokens';
import { GREEK_MAP } from './index';

/** Characters of markup read; a web page's largest formulas stay far below it. */
export const MAX_MATHML_LENGTH = 262_144;
const MAX_MATHML_TOKENS = 12_288;
const MAX_MATHML_DEPTH = 128;

export interface MathmlElement {
	name: string;
	attrs: ReadonlyMap<string, string>;
	children: (MathmlElement | string)[];
}

/** Named characters of MathML beside those of HTML text and the Greek letters. */
const NAMED: Readonly<Record<string, string>> = {
	InvisibleTimes: '\u2062',
	it: '\u2062',
	ApplyFunction: '\u2061',
	af: '\u2061',
	InvisibleComma: '\u2063',
	ic: '\u2063',
	PlusMinus: '±',
	plusmn: '±',
	pm: '±',
	mp: '∓',
	times: '×',
	divide: '÷',
	div: '÷',
	middot: '·',
	sdot: '⋅',
	minus: '−',
	le: '≤',
	leq: '≤',
	ge: '≥',
	geq: '≥',
	ne: '≠',
	approx: '≈',
	asymp: '≈',
	equiv: '≡',
	cong: '≅',
	sim: '∼',
	prop: '∝',
	infin: '∞',
	part: '∂',
	PartialD: '∂',
	nabla: '∇',
	Del: '∇',
	forall: '∀',
	ForAll: '∀',
	exist: '∃',
	Exists: '∃',
	isin: '∈',
	in: '∈',
	notin: '∉',
	sub: '⊂',
	sube: '⊆',
	sup: '⊃',
	supe: '⊇',
	cup: '∪',
	cap: '∩',
	and: '∧',
	or: '∨',
	not: '¬',
	empty: '∅',
	rarr: '→',
	RightArrow: '→',
	larr: '←',
	LeftArrow: '←',
	harr: '↔',
	rArr: '⇒',
	Implies: '⇒',
	lArr: '⇐',
	hArr: '⇔',
	sum: '∑',
	Sum: '∑',
	prod: '∏',
	Product: '∏',
	int: '∫',
	Integral: '∫',
	conint: '∮',
	lang: '⟨',
	langle: '⟨',
	rang: '⟩',
	rangle: '⟩',
	lceil: '⌈',
	rceil: '⌉',
	lfloor: '⌊',
	rfloor: '⌋',
	Vert: '‖',
	verbar: '|',
	prime: '′',
	Prime: '″',
	OverBar: '‾',
	UnderBar: '_',
	Hat: '^',
	OverBrace: '⏞',
	UnderBrace: '⏟',
	deg: '°',
	ell: 'ℓ',
	hbar: 'ℏ',
	Ropf: 'ℝ',
	reals: 'ℝ',
	Copf: 'ℂ',
	Nopf: 'ℕ',
	Zopf: 'ℤ',
	Qopf: 'ℚ',
	dd: 'ⅆ',
	DifferentialD: 'ⅆ',
	ee: 'ⅇ',
	ExponentialE: 'ⅇ',
	ii: 'ⅈ',
	ImaginaryI: 'ⅈ',
	ctdot: '⋯',
	vellip: '⋮',
	dtdot: '⋱',
	ThinSpace: '\u2009',
	MediumSpace: '\u205f',
	NoBreak: '',
};

/** `markup` with its named characters, other than those the tokenizer knows, written out. */
function withNamedCharacters(markup: string): string {
	return markup.replace(/&([A-Za-z]{2,32});/g, (whole, name: string) => {
		if (Object.hasOwn(NAMED, name)) return NAMED[name]!;
		return Object.hasOwn(GREEK_MAP, `\\${name}`) ? GREEK_MAP[`\\${name}`]! : whole;
	});
}

/** The tokenizer skips what is in a `<math>`; a prefixed one, which means the same here, it reads. */
const withReadableRoot = (markup: string): string =>
	markup.replace(/<math(?=[\s/>])/i, '<mml:math');

/** CDATA sections, which HTML does not have, as the text they hold. */
function withReadableCdata(markup: string): string {
	let read = '';
	let at = 0;
	for (;;) {
		const start = markup.indexOf('<![CDATA[', at);
		const end = start < 0 ? -1 : markup.indexOf(']]>', start + 9);
		if (end < 0) return read + markup.slice(at);
		const text = markup.slice(start + 9, end);
		read += markup.slice(at, start) + text.replace(/&/g, '&amp;').replace(/</g, '&lt;');
		at = end + 3;
	}
}

/** The elements that only HTML has and that are never closed. */
const VOID = new Set(['br', 'hr', 'img', 'input', 'link', 'meta', 'wbr']);

/** The `<math>` element of `markup`. Throws when it goes past a limit; `undefined` without one. */
export function parseMathml(markup: string): MathmlElement | undefined {
	if (markup.length > MAX_MATHML_LENGTH) throw new Error('MathML exceeds the size limit');
	const source = withNamedCharacters(withReadableRoot(withReadableCdata(markup)));
	const tokens = tokenizeHtml(source, MAX_MATHML_TOKENS);
	if (tokens.length >= MAX_MATHML_TOKENS) throw new Error('MathML exceeds the element limit');
	const top: MathmlElement = { name: '', attrs: new Map(), children: [] };
	const open = [top];
	for (const token of tokens) {
		const parent = open[open.length - 1]!;
		if (token.kind === 'text') {
			if (token.text) parent.children.push(token.text);
		} else if (token.kind === 'open') {
			const element: MathmlElement = {
				name: token.name.slice(token.name.indexOf(':') + 1),
				attrs: token.attrs,
				children: [],
			};
			parent.children.push(element);
			if (token.selfClosing || VOID.has(element.name)) continue;
			if (open.length > MAX_MATHML_DEPTH) throw new Error('MathML nesting exceeds the limit');
			open.push(element);
		} else if (token.kind === 'close') {
			const name = token.name.slice(token.name.indexOf(':') + 1);
			let at = open.length - 1;
			while (at > 0 && open[at]!.name !== name) at--;
			if (at > 0) open.length = at;
		}
	}
	return top.children.find(
		(child): child is MathmlElement => typeof child === 'object' && child.name === 'math',
	);
}

/** Whether an element says the formula in another notation, beside the one that is shown. */
export const isMathmlAnnotation = ({ name }: MathmlElement): boolean =>
	name === 'annotation' || name === 'annotation-xml';

/** The LaTeX of a `<semantics>` element, for one that shows nothing itself. */
export function mathmlAnnotatedTex(element: MathmlElement): string {
	const tex = element.children.find(
		(child): child is MathmlElement =>
			typeof child === 'object' &&
			child.name === 'annotation' &&
			/\btex\b|latex/i.test(child.attrs.get('encoding') ?? ''),
	);
	return (tex?.children.filter((child) => typeof child === 'string').join('') ?? '').trim();
}

/** The characters in `element`, with white space as MathML reads it. */
export function mathmlTokenText(element: MathmlElement): string {
	const pieces: string[] = [];
	const collect = (node: MathmlElement): void => {
		for (const child of node.children) {
			if (typeof child === 'string') pieces.push(child);
			else if (child.name === 'mglyph' || child.name === 'img')
				pieces.push(child.attrs.get('alt')?.slice(0, 256) ?? '');
			else if (!isMathmlAnnotation(child)) collect(child);
		}
	};
	collect(element);
	return pieces
		.join('')
		.replace(/[ \t\n\r\f]+/g, ' ')
		.replace(/^ | $/g, '')
		.replaceAll('\u00a0', ' ');
}

/** What a formula shows, as words: for where it cannot be an equation. */
export function mathmlText(markup: string): string {
	const words: string[] = [];
	let annotated = '';
	const collect = (node: MathmlElement): void => {
		if (node.name === 'semantics') annotated ||= mathmlAnnotatedTex(node);
		for (const child of node.children) {
			if (typeof child === 'string') {
				const word = child.replace(/[\u2061-\u2064]/g, '').trim();
				if (word) words.push(word);
			} else if (!isMathmlAnnotation(child)) collect(child);
		}
	};
	try {
		const root = parseMathml(markup);
		if (root) collect(root);
	} catch {
		// Past a limit: the words without the structure, as far as the limit goes.
		for (const token of tokenizeHtml(withReadableRoot(markup.slice(0, MAX_MATHML_LENGTH)))) {
			if (token.kind === 'text' && token.text.trim()) words.push(token.text.trim());
		}
	}
	return words.join(' ') || annotated;
}
