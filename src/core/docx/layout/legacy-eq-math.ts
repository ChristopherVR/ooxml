import { mergeSiblings } from '../../math/latex-omml-siblings';
import type { OmmlNode } from '../../math/omml-node';
import { ommlToXml } from '../../math/omml-to-xml';
import type { TextRun } from '../model';

const on = { '@_val': '1' };
const value = (text: string | number) => ({ '@_val': String(text) });

/** The switches that take operands, and the options each may have before them. */
const OPTIONS: Readonly<Record<string, RegExp | undefined>> = {
	a: /\\(?:(a[lcr])|(co|vs|hs)\s*(\d{1,3}))\s*/iuy,
	b: /\\([lrb]c)\s*\\(\S)\s*/iuy,
	d: /\\(?:(li)|(fo|ba)\s*(\d{1,3}))\s*/iuy,
	i: /\\(?:(su|pr|in)|([fv]c)\s*\\(\S))\s*/iuy,
	o: /\\(a[lcr])\s*/iuy,
	s: /\\(ai|up|di|do)\s*(\d{1,3})?\s*/iuy,
	x: /\\(to|bo|le|ri)\s*/iuy,
};
const CLOSING: Readonly<Record<string, string>> = { '(': ')', '[': ']', '{': '}', '<': '>' };
const ALIGN: Readonly<Record<string, string>> = { al: 'left', ac: 'center', ar: 'right' };
const MAX_POINTS = 127;

/**
 * A transient Office Math tree for Print Layout (some of it private, see `omml-box-legacy.ts`).
 * Never replace the stored EQ instruction. `runs` are the instruction's runs in order, whose bold
 * and italic their text keeps.
 */
export function legacyEqMath(code: string, runs: readonly TextRun[] = []): string | undefined {
	const start = /^\s*EQ\s+/iu.exec(code);
	// Bound both the text passed to the math renderer and the depth of its box tree.
	if (!start || code.length > 8192) return undefined;
	let at = start[0].length;
	const end = code.trimEnd().length;
	let switches = 0;
	// A semicolon list separator lets a comma stand for the decimal point.
	let separator = ',';
	for (let i = at; i < code.length; i++) {
		if (code[i] === '\\') i++;
		else if (code[i] === ';') {
			separator = ';';
			break;
		}
	}
	const opening = /\\([abdfilorsx])\s*/iuy;
	const styles: string[] = [];
	for (const run of runs) {
		const style = (run.bold ? 'b' : '') + (run.italic ? 'i' : '');
		for (let i = run.fieldCode?.length ?? 0; i > 0; i--) styles.push(style);
	}

	function textRun(text: string, style = ''): OmmlNode {
		return {
			'm:r': {
				'm:rPr': { 'm:nor': {} },
				...(style && {
					'w:rPr': {
						...(style.includes('b') && { 'w:b': {} }),
						...(style.includes('i') && { 'w:i': {} }),
					},
				}),
				'm:t': text,
			},
		};
	}

	/**
	 * Text and switches in the order written, on one line: an operand, up to the next separator, or
	 * the `whole` field. Parentheses that match are text, as in Microsoft's examples of the field
	 * (`f(x) =\b(...)`, `\i\in(0,1,f(t) dt)`). Undefined when it cannot be read.
	 */
	function content(depth: number, whole = false): OmmlNode | undefined {
		const parts: OmmlNode[] = [];
		let open = 0;
		let text = '';
		let style: string | undefined;
		function flush() {
			if (text) parts.push(textRun(text, style));
			text = '';
		}
		function add(ch: string, index: number) {
			if (styles[index] !== style) flush();
			style = styles[index];
			text += ch;
		}
		while (at < end) {
			const ch = code[at]!;
			if (!whole && !open && (ch === separator || ch === ')')) break;
			if (ch === separator) return undefined;
			if (ch === '(') open++;
			else if (ch === ')' && --open < 0) return undefined;
			if (ch !== '\\') {
				add(ch, at);
				at++;
			} else if (/[(),;\\]/u.test(code[at + 1] ?? '')) {
				add(code[at + 1]!, at + 1);
				at += 2;
			} else {
				flush();
				const nested = expression(depth + 1, parts.length > 0);
				if (!nested) return undefined;
				parts.push(nested);
			}
		}
		if (open) return undefined;
		flush();
		return parts.length ? mergeSiblings(parts) : {};
	}

	function expression(depth: number, follows = false): OmmlNode | undefined {
		if (depth > 24) return undefined;
		opening.lastIndex = at;
		const kind = opening.exec(code)?.[1]?.toLowerCase();
		if (!kind) return undefined;
		at = opening.lastIndex;
		switches++;
		const options = new Map<string, string>();
		while (code[at] === '\\') {
			const option = OPTIONS[kind];
			if (!option) return undefined;
			option.lastIndex = at;
			const match = option.exec(code);
			if (!match) return undefined;
			// The name, then its number or character.
			const [name = '', argument = ''] = match.slice(1).filter((part) => part !== undefined);
			options.set(name.toLowerCase(), argument);
			at = option.lastIndex;
		}
		if (code[at++] !== '(') return undefined;
		const args: OmmlNode[] = [];
		for (;;) {
			const arg = content(depth);
			if (!arg) return undefined;
			args.push(arg);
			if (code[at] !== separator) break;
			at++;
		}
		if (code[at++] !== ')') return undefined;
		const empty = args.filter((arg) => !Object.keys(arg).length).length;
		// Only an array's cells and an operator's limits may be left out.
		if (empty && kind !== 'a' && kind !== 'i' && kind !== 'd') return undefined;
		const [first = {}, second] = args;
		const single = args.length === 1;
		const align = ['al', 'ar'].find((name) => options.has(name)) ?? 'ac';
		switch (kind) {
			case 'f':
				return args.length === 2 ? { 'm:f': { 'm:num': first, 'm:den': second } } : undefined;
			case 'r':
				if (args.length > 2) return undefined;
				return {
					'm:rad': second
						? { 'm:deg': first, 'm:e': second }
						: { 'm:radPr': { 'm:degHide': on }, 'm:deg': {}, 'm:e': first },
				};
			case 'a':
				return array(args, options, align);
			case 'b':
				return single ? brackets(first, options) : undefined;
			case 'd': {
				if (!single || !empty) return undefined;
				const space = Number(options.get('fo') ?? 0) - Number(options.get('ba') ?? 0);
				// Nothing before it to move back over: what follows would leave the equation.
				if (Math.abs(space) > MAX_POINTS || (space < 0 && !follows)) return undefined;
				return {
					'm:legacyMove': {
						'm:legacyMovePr': {
							'm:space': value(space),
							...(options.has('li') && { 'm:line': on }),
						},
						'm:e': {},
					},
				};
			}
			case 'i':
				return args.length === 3 ? operator(args, options) : undefined;
			case 'l': {
				const list = args.flatMap((arg, index) => (index ? [textRun(separator), arg] : [arg]));
				return mergeSiblings(list);
			}
			case 'o':
				return {
					'm:legacyOver': {
						'm:legacyOverPr': { 'm:jc': value(ALIGN[align]!) },
						'm:e': args as unknown as OmmlNode,
					},
				};
			case 's':
				return single ? moved(first, options) : stacked(args, options);
			case 'x': {
				if (!single) return undefined;
				const sides = { to: 'Top', bo: 'Bot', le: 'Left', ri: 'Right' };
				const hidden = options.size
					? Object.entries(sides).filter(([name]) => !options.has(name))
					: [];
				return {
					'm:borderBox': {
						'm:borderBoxPr': Object.fromEntries(hidden.map(([, side]) => [`m:hide${side}`, on])),
						'm:e': first,
					},
				};
			}
			default:
				return undefined;
		}
	}

	// Text alone, without a switch, is no equation.
	const tree = content(0, true);
	if (!tree || !switches) return undefined;
	const omml = ommlToXml({ 'm:oMath': tree });
	// Space alone, or an array of empty cells, draws nothing: leave the field as it is.
	return /<m:(?:t|nary|d|rad|borderBox|line)\b/u.test(omml) ? omml : undefined;
}

/** `\a`: cells row by row; `\vs` and `\hs` give the spacing of lines and columns in points. */
function array(
	cells: readonly OmmlNode[],
	options: ReadonlyMap<string, string>,
	align: string,
): OmmlNode | undefined {
	const columns = Number(options.get('co') ?? 1);
	const across = options.get('hs');
	const down = Number(options.get('vs') ?? 0);
	if (!columns || Number(across ?? 0) > MAX_POINTS || down > MAX_POINTS) return undefined;
	const rows = [];
	for (let i = 0; i < cells.length; i += columns) rows.push({ 'm:e': cells.slice(i, i + columns) });
	return {
		'm:m': {
			'm:mPr': {
				...(across !== undefined && {
					'm:cGpRule': value(3),
					'm:cGp': value(Number(across) * 20),
				}),
				...(down && { 'm:legacyRowGap': value(down) }),
				'm:mcs': {
					'm:mc': { 'm:mcPr': { 'm:count': value(columns), 'm:mcJc': value(ALIGN[align]!) } },
				},
			},
			'm:mr': rows,
		},
	} as unknown as OmmlNode;
}

/** `\b`: parentheses, or the characters `\lc`, `\rc` and `\bc` name; one side alone is allowed. */
function brackets(content: OmmlNode, options: ReadonlyMap<string, string>): OmmlNode {
	if (!options.size) return { 'm:d': { 'm:e': content } };
	const both = options.get('bc');
	const closing = both && (Object.hasOwn(CLOSING, both) ? CLOSING[both] : both);
	return {
		'm:d': {
			'm:dPr': {
				'm:begChr': value(options.get('lc') ?? both ?? ''),
				'm:endChr': value(options.get('rc') ?? closing ?? ''),
			},
			'm:e': content,
		},
	};
}

/**
 * `\i`: an integral, `\su` a sum, `\pr` a product or another character (`\fc` at its own height,
 * `\vc` as tall as what follows it), with its limits below and above, or beside it with `\in`.
 */
function operator(args: readonly OmmlNode[], options: ReadonlyMap<string, string>): OmmlNode {
	const tall = options.get('vc');
	const sign =
		tall ?? options.get('fc') ?? (options.has('su') ? '∑' : options.has('pr') ? '∏' : '∫');
	return {
		'm:nary': {
			'm:naryPr': {
				'm:chr': value(sign),
				'm:limLoc': value(options.has('in') ? 'subSup' : 'undOvr'),
				...(tall && { 'm:legacyGrow': on }),
			},
			'm:sub': args[0]!,
			'm:sup': args[1]!,
			'm:e': args[2]!,
		},
	};
}

/** `\s`: content raised or lowered (2 points unless given), or with room above or below it. */
function moved(content: OmmlNode, options: ReadonlyMap<string, string>): OmmlNode | undefined {
	if (!options.size) return undefined;
	const points = (name: string) => (options.has(name) ? Number(options.get(name) || 2) : 0);
	const names = ['up', 'do', 'ai', 'di'];
	if (names.some((name) => points(name) > MAX_POINTS)) return undefined;
	return {
		'm:legacyMove': {
			'm:legacyMovePr': {
				'm:up': value(points('up') - points('do')),
				'm:above': value(points('ai')),
				'm:below': value(points('di')),
			},
			'm:e': content,
		},
	};
}

/**
 * `\s` with several elements: superscripts and subscripts stacked and left-aligned. Its options
 * move a single element, so a stack takes only the room `\ai` and `\di` add. Where Word puts the
 * stack against the line is not documented: it is centred on it, like an array.
 */
function stacked(
	elements: readonly OmmlNode[],
	options: ReadonlyMap<string, string>,
): OmmlNode | undefined {
	if (options.has('up') || options.has('do')) return undefined;
	const stack = array(elements, new Map(), 'al');
	return stack && options.size ? moved(stack, options) : stack;
}
