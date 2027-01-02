// A web page often holds a formula twice: as maths for a screen reader, and beside it as the drawing
// one sees, which is hidden from it (`aria-hidden`). Only the maths is read then.
import type { HtmlToken } from '../text/html-tokens';

interface OpenElement {
	name: string;
	start: number;
	isHidden: boolean;
	hasMath: boolean;
	/** It shows something beside the maths and what is hidden. */
	hasText: boolean;
	/** The hidden pieces right in it, as token ranges. */
	hidden: [start: number, end: number][];
}

const VOID = new Set('area base br col embed hr img input link meta param track wbr'.split(' '));

/**
 * `tokens` (read with the `math` option) without the drawings of formulas: what is hidden from a
 * screen reader in an element that shows nothing else but maths. Linear in the tokens.
 */
export function withoutDrawnFormulas(tokens: readonly HtmlToken[]): readonly HtmlToken[] {
	const isMath = (token: HtmlToken) => token.kind === 'open' && token.name === 'math';
	if (!tokens.some(isMath)) return tokens;
	const open: OpenElement[] = [];
	const names = new Map<string, number>();
	const drawn: [start: number, end: number][] = [];
	const start = (name: string, at: number, isHidden = false): void => {
		open.push({ name, start: at, isHidden, hasMath: false, hasText: false, hidden: [] });
		names.set(name, (names.get(name) ?? 0) + 1);
	};
	const finish = (end: number): void => {
		const element = open.pop()!;
		names.set(element.name, names.get(element.name)! - 1);
		if (element.hasMath && !element.hasText) drawn.push(...element.hidden);
		const parent = open.at(-1);
		if (!parent) return;
		if (element.isHidden) {
			parent.hidden.push([element.start, end]);
			return;
		}
		parent.hasMath ||= element.hasMath;
		parent.hasText ||= element.hasText;
	};
	start('#root', 0);
	for (const [at, token] of tokens.entries()) {
		const top = open.at(-1)!;
		if (token.kind === 'text') top.hasText ||= token.text.trim() !== '';
		else if (token.kind === 'open') {
			if (token.name === 'math') top.hasMath = true;
			else if (!token.selfClosing && !VOID.has(token.name))
				start(token.name, at, token.attrs.get('aria-hidden')?.toLowerCase() === 'true');
		} else if (token.kind === 'close' && names.get(token.name)) {
			while (open.at(-1)!.name !== token.name) finish(at);
			finish(at + 1);
		}
	}
	while (open.length > 0) finish(tokens.length);
	if (drawn.length === 0) return tokens;
	drawn.sort(([a], [b]) => a - b);
	const kept: HtmlToken[] = [];
	let from = 0;
	for (const [first, end] of drawn) {
		// One in another is gone with it.
		for (let at = from; at < first; at++) kept.push(tokens[at]!);
		from = Math.max(from, end);
	}
	for (let at = from; at < tokens.length; at++) kept.push(tokens[at]!);
	return kept;
}
