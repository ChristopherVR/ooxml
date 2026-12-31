/**
 * DrawingML for a design's master and layouts: theme colours, decoration, and the text defaults
 * placeholders inherit. Nothing here writes a literal colour or a font name.
 *
 * @module outline/deck-design-xml
 */
import { themeColorRefToXml } from '../color/theme-color-ref';
import { escAttr, escText } from '../ppt/pptx/xml-utils';
import type { PptxThemeColorRef } from '../types/color-ref';
import type { XmlObject } from '../types/common';
import type { DecorShape } from './deck-design-types';

const EMU = 9525;
const emu = (px: number) => Math.round(px * EMU);
const DECORATIVE =
	'<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext></a:extLst>';

export function solidFillXml(ref: PptxThemeColorRef): string {
	const { '@_val': scheme, ...adjust } = themeColorRefToXml(ref);
	const children = Object.entries(adjust)
		.map(([name, node]) => `<${name} val="${(node as XmlObject)['@_val']}"/>`)
		.join('');
	return `<a:solidFill><a:schemeClr val="${scheme}">${children}</a:schemeClr></a:solidFill>`;
}

const colorXml = (ref: PptxThemeColorRef) => solidFillXml(ref).slice(13, -14);

export const backgroundXml = (ref: PptxThemeColorRef): string =>
	`<p:bg><p:bgPr>${solidFillXml(ref)}<a:effectLst/></p:bgPr></p:bg>`;

const POINTS = { M: 1, L: 1, C: 3, Z: 0 } as const;
const COMMANDS = { M: 'moveTo', L: 'lnTo', C: 'cubicBezTo', Z: 'close' } as const;

/** Path data made of absolute `M`, `L`, `C` and `Z`, on the box of the shape. */
function pathXml(path: string, width: number, height: number): string {
	const tokens = path.split(' ');
	let out = '';
	while (tokens.length) {
		const command = tokens.shift() as keyof typeof POINTS;
		const points = tokens.splice(0, POINTS[command] * 2).map((value) => emu(Number(value)));
		let inner = '';
		for (let i = 0; i < points.length; i += 2)
			inner += `<a:pt x="${points[i]}" y="${points[i + 1]}"/>`;
		const name = COMMANDS[command];
		out += inner ? `<a:${name}>${inner}</a:${name}>` : `<a:${name}/>`;
	}
	return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="${emu(width)}" h="${emu(height)}">${out}</a:path></a:pathLst></a:custGeom>`;
}

function fillXml(fill: DecorShape['fill']): string {
	if (!fill) return '<a:noFill/>';
	if ('scheme' in fill) return solidFillXml(fill);
	const [from, to] = fill;
	return `<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0">${colorXml(from)}</a:gs><a:gs pos="100000">${colorXml(to)}</a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>`;
}

/** Decoration, behind the placeholders and hidden from screen readers. */
export function decorXml(shapes: readonly DecorShape[]): string {
	return shapes
		.map((shape, i) => {
			const { x, y, width, height, line } = shape;
			const geometry = shape.path
				? pathXml(shape.path, width, height)
				: `<a:prstGeom prst="${shape.preset ?? 'rect'}"><a:avLst/></a:prstGeom>`;
			const outline = line
				? `<a:ln w="${emu(line.width)}">${solidFillXml(line.color)}</a:ln>`
				: '<a:ln><a:noFill/></a:ln>';
			return `<p:sp><p:nvSpPr><p:cNvPr id="${100 + i}" name="Decoration ${i + 1}">${DECORATIVE}</p:cNvPr><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(width)}" cy="${emu(height)}"/></a:xfrm>${geometry}${fillXml(shape.fill)}${outline}</p:spPr></p:sp>`;
		})
		.join('');
}

export interface TextLook {
	/** Points. */
	size: number;
	color: PptxThemeColorRef;
	bold?: boolean;
	italic?: boolean;
	heading?: boolean;
	align?: 'l' | 'ctr' | 'r';
	/** Space before the paragraph, points. */
	before?: number;
	/** Percent of single spacing. */
	leading?: number;
	/** Bullet colour. Without one the paragraph has no bullet. */
	bullet?: PptxThemeColorRef;
	/** Left edge of the text, px. The bullet hangs in this room. */
	indent?: number;
	hanging?: number;
}

/** One `a:lvlNpPr` per look, from level 1. */
export function levelsXml(looks: readonly TextLook[]): string {
	return looks
		.map((look, i) => {
			const left = look.indent ?? 0;
			const bullet = look.bullet
				? `<a:buClr>${colorXml(look.bullet)}</a:buClr><a:buFont typeface="Arial"/><a:buChar char="&#x2022;"/>`
				: '<a:buNone/>';
			const font = look.heading ? 'mj' : 'mn';
			return `<a:lvl${i + 1}pPr marL="${emu(left)}" indent="${-emu(look.bullet ? (look.hanging ?? left) : 0)}" algn="${look.align ?? 'l'}" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="${(look.leading ?? 100) * 1000}"/></a:lnSpc><a:spcBef><a:spcPts val="${Math.round((look.before ?? 0) * 100)}"/></a:spcBef>${bullet}<a:defRPr sz="${look.size * 100}" b="${look.bold ? 1 : 0}" i="${look.italic ? 1 : 0}" kern="1200">${solidFillXml(look.color)}<a:latin typeface="+${font}-lt"/><a:ea typeface="+${font}-ea"/><a:cs typeface="+${font}-cs"/></a:defRPr></a:lvl${i + 1}pPr>`;
		})
		.join('');
}

/** A placeholder's body: no insets, so text lines up with the edges of tables and panels. */
export function textXml(
	looks: readonly TextLook[],
	prompt: string | readonly string[],
	anchor: 't' | 'ctr' | 'b' = 't',
): string {
	const lines = typeof prompt === 'string' ? [prompt] : prompt;
	const paragraphs = lines
		.map((line, i) => {
			const level = i ? ` lvl="${i}"` : '';
			return `<a:p><a:pPr${level}/><a:r><a:rPr lang="en-US"/><a:t>${escText(line)}</a:t></a:r></a:p>`;
		})
		.join('');
	return `<a:bodyPr vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="${escAttr(anchor)}"><a:normAutofit/></a:bodyPr><a:lstStyle>${levelsXml(looks)}</a:lstStyle>${paragraphs}`;
}

/** The body of a slide number: a field, so it follows the slide. */
export function slideNumberXml(look: TextLook): string {
	return `<a:bodyPr vert="horz" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle>${levelsXml([look])}</a:lstStyle><a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>&#x2039;#&#x203A;</a:t></a:fld></a:p>`;
}
