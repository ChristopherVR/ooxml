/**
 * The tables of a web page or spreadsheet on the clipboard: the page stays as it is, only the tags
 * of its tables are written again, with what the page's CSS makes of them in the attributes of
 * `table-data.ts`, and what the text of a cell has from the cell and the table in tags around it.
 */
import { startTag, tokenizeHtml, type HtmlToken, type TagPlaces } from './html-tokens';
import { cssColour, type Css } from './table-css-borders';
import { ClipboardTableReader } from './table-reader';

const BLOCKS = /^(?:p|div|h[1-6]|ul|ol|li|table|pre|blockquote|section|article)$/;

/** `html` with the formatting of its tables where the editor reads it. */
export function readTablesOfHtml(html: string): string {
	if (!/<table[\s>]/i.test(html)) return html;
	const places: TagPlaces = new Map();
	const tokens = tokenizeHtml(html, places);
	const reader = new ClipboardTableReader(html, tokens);
	let out = '';
	let from = 0;
	tokens.forEach((token, index) => {
		if (token.kind === 'close') reader.close(token.name);
		if (token.kind !== 'open' || token.selfClosing) return;
		const read = reader.open(token, index);
		if (!read) return;
		const { attrs, name } = token;
		const [start, end] = places.get(token)!;
		out +=
			html.slice(from, start) + startTag(name, { ...Object.fromEntries(attrs), ...read.attrs });
		if (read.text) out += textTags(read.text, name === 'th', textOnly(tokens, index));
		from = end;
	});
	return out + html.slice(from);
}

/**
 * The tags around the text of a cell that give it what the cell does; the end of the cell closes
 * them. A heading cell is bold and centred unless the page says otherwise.
 */
function textTags(css: Css, isHeading: boolean, alone: boolean): string {
	const says = (name: string, what: RegExp) => what.test(css.get(name) ?? '');
	const align = css.get('text-align') ?? (isHeading ? 'center' : '');
	const weight = css.get('font-weight') ?? (isHeading ? 'bold' : '');
	const font = ['font-family', 'font-size']
		.filter((name) => css.has(name))
		.map((name) => `${name}:${css.get(name)}`);
	const colour = cssColour(css.get('color'));
	if (colour && colour !== 'auto') font.push(`color:#${colour}`);
	return [
		alone && /^(?:left|right|center|justify)$/i.test(align)
			? `<p style="text-align:${align.toLowerCase()}">`
			: '',
		font.length ? startTag('span', { style: font.join(';') }) : '',
		/^(?:bold|bolder|[6-9]00)$/i.test(weight) ? '<b>' : '',
		says('font-style', /italic|oblique/i) ? '<i>' : '',
		says('text-decoration', /underline/i) ? '<u>' : '',
		says('text-decoration', /line-through/i) ? '<s>' : '',
	].join('');
}

/** Whether the cell at `index` holds text alone: the next block or end of the cell decides. */
function textOnly(tokens: readonly HtmlToken[], index: number): boolean {
	for (let at = index + 1; at < tokens.length; at++) {
		const token = tokens[at]!;
		if (token.kind === 'open' && BLOCKS.test(token.name)) return false;
		if (token.kind === 'open' && /^(?:td|th|tr)$/.test(token.name)) return true;
		if (token.kind === 'close' && /^(?:td|th|tr|table)$/.test(token.name)) return true;
	}
	return true;
}
