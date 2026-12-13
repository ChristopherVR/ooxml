import { isSafeHyperlinkHref } from '../opc/safe-href';
import { escapeAttr, escapeText } from '../xml/lite-node';

interface ClipboardRun {
	text: string;
	/** Resolved text style. Sizes use CSS pixels at 96 dpi. */
	style?: {
		fontFamily?: string | undefined;
		fontSize?: number | undefined;
		color?: string | undefined;
		bold?: boolean | undefined;
		italic?: boolean | undefined;
		underline?: boolean | undefined;
		strikethrough?: boolean | undefined;
		hyperlink?: string | undefined;
	};
}

/** RTF Unicode escapes carry signed UTF-16 code units, including both halves
 * of supplementary characters. Never interpolate document text as controls. */
function literal(text: string): string {
	return text.replace(/\r\n|[\\{}\t\r\n]|[^\x20-\x7e]/g, (value) => {
		if (value === '\t') return '\\tab ';
		if (value === '\r\n' || value === '\r' || value === '\n') return '\\line ';
		if (value === '\\' || value === '{' || value === '}') return '\\' + value;
		return `\\u${(value.charCodeAt(0) << 16) >> 16}?`;
	});
}

/** Optional representations for external applications. Skip these, keeping
 * plain text, if expanding the selection would require an oversized clipboard. */
export function clipboardRichText(runs: Iterable<ClipboardRun>) {
	const colors = new Map<string, number>();
	const fonts = new Map<string, number>();
	const html: string[] = [];
	const rtf: string[] = [];
	let remaining = 4_000_000;
	for (const { text, style = {} } of runs) {
		if (!text) continue;
		if (html.length >= 32768 || text.length > Math.min(remaining, 500_000)) return;
		const css: string[] = [];
		const controls: string[] = [];
		const family = style.fontFamily;
		if (family && /^[\p{L}\p{N} ._-]{1,80}$/u.test(family) && fonts.size < 1024) {
			if (!fonts.has(family)) fonts.set(family, fonts.size + 1);
			controls.push(`\\f${fonts.get(family)}`);
			css.push(`font-family:'${family}'`);
		}
		const px = style.fontSize;
		if (px && px >= 1 && px <= 2000) {
			controls.push(`\\fs${Math.round(px * 1.5)}`);
			css.push(`font-size:${px * 0.75}pt`);
		}
		const color = /^#?([0-9a-f]{6})$/i.exec(style.color ?? '')?.[1]?.toUpperCase();
		if (color && colors.size < 4096) {
			if (!colors.has(color)) colors.set(color, colors.size + 1);
			controls.push(`\\cf${colors.get(color)}`);
			css.push(`color:#${color}`);
		}
		if (style.bold) {
			css.push('font-weight:bold');
			controls.push('\\b');
		}
		if (style.italic) {
			css.push('font-style:italic');
			controls.push('\\i');
		}
		const decoration = [];
		if (style.underline) {
			decoration.push('underline');
			controls.push('\\ul');
		}
		if (style.strikethrough) {
			decoration.push('line-through');
			controls.push('\\strike');
		}
		if (decoration.length) css.push(`text-decoration:${decoration.join(' ')}`);
		let span = escapeText(text.replace(/\r\n?/g, '\n')).replace(/\n/g, '<br>');
		let group = `{${controls.join('')}${controls.length ? ' ' : ''}${literal(text)}}`;
		if (css.length) span = `<span style="${css.join(';')}">${span}</span>`;
		const url = style.hyperlink;
		if (url && url.length <= 2048 && !/["\\{}\s\p{Cc}]/u.test(url) && isSafeHyperlinkHref(url)) {
			span = `<a href="${escapeAttr(url)}">${span}</a>`;
			group = `{\\field{\\*\\fldinst HYPERLINK "${literal(url)}"}{\\fldrslt ${group}}}`;
		}
		remaining -= span.length + group.length;
		if (remaining < 0) return;
		html.push(span);
		rtf.push(group);
	}
	if (!html.length) return;
	const faces = [...fonts].map(([name, id]) => `{\\f${id}\\fnil ${literal(name)};}`);
	const palette = [...colors.keys()].map((hex) => {
		const rgb = Number.parseInt(hex, 16);
		return `\\red${rgb >> 16}\\green${(rgb >> 8) & 255}\\blue${rgb & 255};`;
	});
	return {
		html: `<div style="white-space:pre-wrap">${html.join('')}</div>`,
		rtf:
			'{\\rtf1\\ansi\\deff0\\uc1{\\fonttbl{\\f0\\fnil Arial;}' +
			faces.join('') +
			'}{\\colortbl;' +
			palette.join('') +
			'}' +
			rtf.join('') +
			'}',
	};
}
