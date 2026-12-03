// A mail body's HTML as a flow of paragraphs, without a DOM: paragraphs and headings, line breaks,
// bulleted and numbered lists, quotes, preformatted text, rules, bold / italic / underline /
// strike / colour runs, links and pictures. Tables are read row by row; CSS layout is not applied.
// Nothing is fetched or executed: the shared tokenizer drops scripts and styles.

import { parseCssColorHex, parseCssDeclarations, tokenizeHtml } from '../text/html-tokens';

export interface EmailTextStyle {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	monospace?: boolean;
	/** `RRGGBB`. */
	color?: string;
	href?: string;
}

export type EmailInline =
	| ({ kind: 'text'; text: string } & EmailTextStyle)
	| { kind: 'image'; src: string; alt?: string; width?: number; height?: number }
	| { kind: 'break' };

export type EmailBlock =
	| {
			kind: 'paragraph';
			inlines: EmailInline[];
			/** List and quote nesting, in steps. */
			indent: number;
			/** A list item's bullet or number. */
			marker?: string;
			heading?: number;
			preformatted?: boolean;
	  }
	| { kind: 'rule' };

export interface EmailHtmlFlow {
	blocks: EmailBlock[];
	/** Features the flow drops or simplifies, for the export report. */
	simplified: string[];
}

const BULLET = String.fromCharCode(0x2022);
const EM_SPACE = String.fromCharCode(0x2003);

const BLOCKS = new Set([
	'p',
	'div',
	'section',
	'article',
	'header',
	'footer',
	'main',
	'nav',
	'aside',
	'center',
	'address',
	'figure',
	'figcaption',
	'dl',
	'dt',
	'dd',
	'table',
	'tbody',
	'thead',
	'tfoot',
	'tr',
	'body',
	'html',
	'form',
	'fieldset',
]);
const INLINE_STYLES: Readonly<Record<string, EmailTextStyle>> = {
	b: { bold: true },
	strong: { bold: true },
	i: { italic: true },
	em: { italic: true },
	cite: { italic: true },
	u: { underline: true },
	ins: { underline: true },
	s: { strike: true },
	strike: { strike: true },
	del: { strike: true },
	code: { monospace: true },
	tt: { monospace: true },
	kbd: { monospace: true },
	samp: { monospace: true },
};

function cssStyle(style: string | undefined): EmailTextStyle {
	if (!style) return {};
	const css = parseCssDeclarations(style);
	const out: EmailTextStyle = {};
	const weight = css.get('font-weight');
	if (weight === 'bold' || weight === 'bolder' || Number(weight) >= 600) out.bold = true;
	if (css.get('font-style') === 'italic') out.italic = true;
	const decoration = css.get('text-decoration') ?? css.get('text-decoration-line') ?? '';
	if (decoration.includes('underline')) out.underline = true;
	if (decoration.includes('line-through')) out.strike = true;
	const color = css.get('color');
	const hex = color ? parseCssColorHex(color) : undefined;
	if (hex) out.color = hex;
	if (/monospace|courier|consolas/i.test(css.get('font-family') ?? '')) out.monospace = true;
	return out;
}

const pixels = (value: string | undefined): number | undefined => {
	const number = value ? Number.parseFloat(value) : NaN;
	return Number.isFinite(number) && number > 0 && number < 20000 && !value?.includes('%')
		? number
		: undefined;
};

/** The paragraphs of an HTML mail body. `maxTokens` bounds the work for hostile markup. */
export function emailHtmlBlocks(html: string, maxTokens = 200_000): EmailHtmlFlow {
	const blocks: EmailBlock[] = [];
	const simplified = new Set<string>();
	const styles: { name: string; style: EmailTextStyle }[] = [];
	const lists: { ordered: boolean; next: number }[] = [];
	let quote = 0;
	let pre = 0;
	let heading: number | undefined;
	let current: Extract<EmailBlock, { kind: 'paragraph' }> | undefined;
	let pendingSpace = false;
	let cellInRow = 0;

	const style = (): EmailTextStyle => Object.assign({}, ...styles.map((entry) => entry.style));
	const paragraph = () =>
		(current ??= {
			kind: 'paragraph',
			inlines: [],
			indent: lists.length + quote,
			...(heading && { heading }),
			...(pre && { preformatted: true }),
		});
	const flush = () => {
		if (!current) return;
		const last = current.inlines.at(-1);
		if (last?.kind === 'text') last.text = last.text.replace(/[ \t\n]+$/, '');
		const visible = current.inlines.some(
			(inline) => inline.kind !== 'text' || inline.text.replace(/[ \t\n]+/g, '') !== '',
		);
		if (visible || current.marker) blocks.push(current);
		current = undefined;
		pendingSpace = false;
	};
	const addText = (raw: string) => {
		if (pre) {
			const lines = raw.split(/\r\n|\r|\n/);
			lines.forEach((line, index) => {
				if (index) paragraph().inlines.push({ kind: 'break' });
				if (line) paragraph().inlines.push({ kind: 'text', text: line, ...style() });
			});
			return;
		}
		const collapsed = raw.replace(/[ \t\r\n\f]+/g, ' ');
		if (collapsed === ' ') {
			if (current) pendingSpace = true;
			return;
		}
		let text = collapsed;
		if (!current || current.inlines.at(-1)?.kind === 'break') text = text.replace(/^ /, '');
		else if (pendingSpace && !text.startsWith(' ')) text = ` ${text}`;
		pendingSpace = text.endsWith(' ');
		if (pendingSpace) text = text.slice(0, -1);
		if (text) paragraph().inlines.push({ kind: 'text', text, ...style() });
	};

	for (const token of tokenizeHtml(html, maxTokens)) {
		if (token.kind === 'text') {
			addText(token.text);
			continue;
		}
		if (token.kind === 'conditional') continue;
		const name = token.name;
		if (token.kind === 'open') {
			const attrs = token.attrs;
			if (name === 'br') {
				paragraph().inlines.push({ kind: 'break' });
				pendingSpace = false;
			} else if (name === 'hr') {
				flush();
				blocks.push({ kind: 'rule' });
			} else if (name === 'img') {
				const src = attrs.get('src') ?? '';
				const css = parseCssDeclarations(attrs.get('style') ?? '');
				const width = pixels(attrs.get('width') ?? css.get('width'));
				const height = pixels(attrs.get('height') ?? css.get('height'));
				const alt = attrs.get('alt');
				if (pendingSpace) addText(' ');
				paragraph().inlines.push({
					kind: 'image',
					src,
					...(alt && { alt }),
					...(width && { width }),
					...(height && { height }),
				});
			} else if (name === 'ul' || name === 'ol') {
				flush();
				const start = Number.parseInt(attrs.get('start') ?? '1', 10);
				if (lists.length < 32)
					lists.push({ ordered: name === 'ol', next: Number.isFinite(start) ? start : 1 });
			} else if (name === 'li') {
				flush();
				const list = lists.at(-1);
				const item = paragraph();
				item.indent = Math.max(1, lists.length) + quote;
				item.marker = list?.ordered ? `${list.next++}.` : BULLET;
			} else if (name === 'blockquote') {
				flush();
				if (quote < 32) quote++;
			} else if (name === 'pre') {
				flush();
				pre++;
			} else if (/^h[1-6]$/.test(name)) {
				flush();
				heading = Number(name[1]);
			} else if (name === 'td' || name === 'th') {
				if (cellInRow++ && current) addText(EM_SPACE);
				simplified.add('Tables are printed as one line of text per row.');
			} else if (name === 'tr') {
				flush();
				cellInRow = 0;
			} else if (BLOCKS.has(name)) flush();
			if (token.selfClosing || name === 'br' || name === 'img' || name === 'hr') continue;
			const inline = INLINE_STYLES[name];
			const href = name === 'a' ? attrs.get('href') : undefined;
			const fontColor = name === 'font' ? parseCssColorHex(attrs.get('color') ?? '') : undefined;
			const own = {
				...inline,
				...cssStyle(attrs.get('style')),
				...(href && { href, underline: true }),
				...(fontColor && { color: fontColor }),
				...(heading && /^h[1-6]$/.test(name) && { bold: true }),
				...(name === 'th' && { bold: true }),
			};
			if (styles.length < 256) styles.push({ name, style: own });
			continue;
		}
		// A close tag ends the innermost element of that name and every element opened inside it.
		const at = styles.map((entry) => entry.name).lastIndexOf(name);
		if (at >= 0) styles.length = at;
		if (name === 'ul' || name === 'ol') {
			flush();
			lists.pop();
		} else if (name === 'blockquote') {
			flush();
			quote = Math.max(0, quote - 1);
		} else if (name === 'pre') {
			flush();
			pre = Math.max(0, pre - 1);
		} else if (/^h[1-6]$/.test(name)) {
			flush();
			heading = undefined;
		} else if (name === 'li' || name === 'tr' || BLOCKS.has(name)) flush();
	}
	flush();
	return { blocks, simplified: [...simplified] };
}

/** A plain-text body as paragraphs: one per line, blank lines kept. */
export function emailTextBlocks(text: string): EmailBlock[] {
	return text.split(/\r\n|\r|\n/).map((line) => ({
		kind: 'paragraph' as const,
		inlines: line ? [{ kind: 'text' as const, text: line.replace(/\t/g, '    ') }] : [],
		indent: 0,
		preformatted: true,
	}));
}
