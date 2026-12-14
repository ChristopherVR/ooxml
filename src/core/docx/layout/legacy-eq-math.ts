import { mergeSiblings } from '../../math/latex-omml-siblings';
import type { OmmlNode } from '../../math/omml-node';
import { ommlToXml } from '../../math/omml-to-xml';

/** A transient Office Math tree for Print Layout. Never replace the stored EQ instruction. */
export function legacyEqMath(code: string): string | undefined {
	const start = /^\s*EQ\s+/iu.exec(code);
	// Bound both the text passed to the math renderer and the depth of its box tree.
	if (!start || code.length > 8192) return undefined;
	let at = start[0].length;
	// A semicolon list separator lets a comma stand for the decimal point.
	let separator = ',';
	for (let i = at; i < code.length; i++) {
		if (code[i] === '\\') i++;
		else if (code[i] === ';') {
			separator = ';';
			break;
		}
	}
	const opening = /\\([frabx])\s*/iuy;
	const option = /\\(ac|co\s*(\d{1,3}))\s*/iuy;

	function operand(depth: number): OmmlNode | undefined {
		const parts: OmmlNode[] = [];
		let text = '';
		function flush() {
			if (!text) return;
			parts.push({ 'm:r': { 'm:rPr': { 'm:nor': {} }, 'm:t': text } });
			text = '';
		}
		while (at < code.length && code[at] !== separator && code[at] !== ')') {
			const ch = code[at]!;
			if (ch === '(') return undefined;
			if (ch !== '\\') {
				text += ch;
				at++;
			} else if (/[(),;\\]/u.test(code[at + 1] ?? '')) {
				text += code[at + 1];
				at += 2;
			} else {
				flush();
				const nested = expression(depth + 1);
				if (!nested) return undefined;
				parts.push(nested);
			}
		}
		flush();
		return parts.length ? mergeSiblings(parts) : undefined;
	}

	function expression(depth: number): OmmlNode | undefined {
		if (depth > 24) return undefined;
		opening.lastIndex = at;
		const kind = opening.exec(code)?.[1]?.toLowerCase();
		if (!kind) return undefined;
		at = opening.lastIndex;
		let columns = 1;
		if (kind === 'a') {
			while (code[at] === '\\') {
				option.lastIndex = at;
				const match = option.exec(code);
				if (!match) return undefined;
				if (match[2]) columns = Number(match[2]);
				at = option.lastIndex;
			}
			if (!columns) return undefined;
		}
		if (code[at++] !== '(') return undefined;
		const args: OmmlNode[] = [];
		for (;;) {
			const arg = operand(depth);
			if (!arg) return undefined;
			args.push(arg);
			if (code[at] !== separator) break;
			at++;
		}
		if (code[at++] !== ')') return undefined;
		const [first, second] = args;
		switch (kind) {
			case 'f':
				return args.length === 2 ? { 'm:f': { 'm:num': first, 'm:den': second } } : undefined;
			case 'r':
				if (args.length > 2) return undefined;
				return {
					'm:rad': second
						? { 'm:deg': first, 'm:e': second }
						: { 'm:radPr': { 'm:degHide': { '@_val': '1' } }, 'm:deg': {}, 'm:e': first },
				};
			case 'a': {
				const rows = [];
				for (let i = 0; i < args.length; i += columns) {
					rows.push({ 'm:e': args.slice(i, i + columns) });
				}
				return { 'm:m': { 'm:mr': rows } };
			}
			case 'b':
			case 'x':
				return args.length === 1
					? { [kind === 'b' ? 'm:d' : 'm:borderBox']: { 'm:e': first } }
					: undefined;
			default:
				return undefined;
		}
	}

	const tree = expression(1);
	return tree && !code.slice(at).trim() ? ommlToXml({ 'm:oMath': tree }) : undefined;
}
