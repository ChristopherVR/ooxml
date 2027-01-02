import { EMU_PER_PIXEL, EMU_PER_POINT, TWIPS_PER_POINT } from '../../units/constants';
import { NS } from '../../xml/index';
import { anchorToPixelBox } from '../layout/anchors';
import { createGridMetrics } from '../layout/metrics';
import type { FormControlObject, Worksheet } from '../model';
import { buttonAssignment, VML_CONTROL_TYPES } from '../read/form-button';
import { controlValues, vmlAnchorText } from './form-control-anchor';
import { vmlIdmapBlocks, type VmlIdAllocator } from './vml-ids';
import { escapeAttr, escapeText } from './xml-out';

const points = (px: number) => `${(px * EMU_PER_PIXEL) / EMU_PER_POINT}pt`;

const hex = (code: number): string => code.toString(16).padStart(4, '0').toUpperCase();

/** A control is found by its name in `id`, where Office spells other characters `_x0020_`. */
const vmlName = (name: string): string =>
	name.replace(/[^\w.-]|_(?=x[\da-f]{4}_)/giu, (char) =>
		char.replace(/[^]/g, (unit) => `_x${hex(unit.charCodeAt(0))}_`),
	);

const NAMESPACES = `xmlns:v="${NS.v}" xmlns:o="${NS.o}" xmlns:x="${NS.xv}"`;
const SHAPE_TYPE =
	'<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe">' +
	'<v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>' +
	'<o:lock v:ext="edit" shapetype="t"/></v:shapetype>';

/** A converted binary sheet or copied sheet has no VML part to carry, and a control from another
 * peer of a shared workbook is not in it. Write standalone form controls, sharing the drawing's id
 * space with cell notes and with the shapes of `base`, the drawing they are added to. */
export function newButtonDrawing(
	sheet: Worksheet,
	buttons: FormControlObject[],
	allocator: VmlIdAllocator,
	preferred: number,
	base?: string,
): string | undefined {
	if (!buttons.length) return base;
	const grid = createGridMetrics(sheet, { zoom: 100 });
	const { ids, blocks } = allocator.allocate(
		buttons.length,
		preferred,
		base ? vmlIdmapBlocks(base) : [],
	);
	const shapes = buttons.map((button, i) => {
		if (button.controlType === 'other' || button.activeX)
			throw new Error('An unsupported control needs its original drawing.');
		const type = VML_CONTROL_TYPES[button.controlType];
		const isButton = button.controlType === 'button';
		const { x, y, w, h } = anchorToPixelBox(sheet, button.anchor, grid);
		const style = `position:absolute;margin-left:${points(x)};margin-top:${points(y)};width:${points(w)};height:${points(h)};z-index:${i + 1}`;
		const macro = button.assignedMacro && buttonAssignment(button.assignedMacro);
		const text = escapeText(button.caption ?? button.name ?? '');
		const font = button.captionFont;
		const family = font?.family ? ` face="${escapeAttr(font.family)}"` : '';
		const size = font?.sizePt ? ` size="${Math.round(font.sizePt * TWIPS_PER_POINT)}"` : '';
		const caption = family || size ? `<font${family}${size}>${text}</font>` : text;
		const spid = `_x0000_s${ids[i]}`;
		const id = button.name ? `${vmlName(button.name)}" o:spid="${spid}` : spid;
		const print = button.printObject === false ? '<x:PrintObject>False</x:PrintObject>' : '';
		const formula = macro ? `<x:FmlaMacro>[0]!${escapeText(macro)}</x:FmlaMacro>` : '';
		// Each stands for what the control does not do (see `read/form-button.ts`).
		const fixed =
			(button.editAs === 'absolute' ? '<x:MoveWithCells/>' : '') +
			(button.editAs ? '<x:SizeWithCells/>' : '');
		const face = isButton ? ' o:button="t" fillcolor="buttonFace [67]"' : ' filled="f" stroked="f"';
		const fill = isButton ? '<v:fill color2="buttonFace [67]" o:detectmouseclick="t"/>' : '';
		const align = isButton
			? '<x:TextHAlign>Center</x:TextHAlign><x:TextVAlign>Center</x:TextVAlign>'
			: '';
		const values = [...controlValues(button)]
			.map(([name, value]) => `<x:${name}>${escapeText(value)}</x:${name}>`)
			.join('');
		return (
			`<v:shape${base ? ` ${NAMESPACES}` : ''} id="${id}" type="#_x0000_t201" style="${style}"${face} o:insetmode="auto">` +
			`${fill}<o:lock v:ext="edit" rotation="t"/>` +
			`<v:textbox style="mso-direction-alt:auto"><div style="text-align:${isButton ? 'center' : 'left'}">${caption}</div></v:textbox>` +
			`<x:ClientData ObjectType="${type}">${fixed}<x:Anchor>${vmlAnchorText(button.anchor)}</x:Anchor>${print}` +
			`<x:AutoFill>False</x:AutoFill>${formula}${align}${values}</x:ClientData></v:shape>`
		);
	});
	if (base) {
		const end = base.lastIndexOf('</');
		const type = base.includes('"_x0000_t201"')
			? ''
			: SHAPE_TYPE.replace('<v:shapetype', `<v:shapetype ${NAMESPACES}`);
		return (
			base
				.slice(0, end)
				.replace(/(<(?:[\w.-]+:)?idmap\b[^>]*\bdata\s*=\s*["'])[^"']*/, `$1${blocks.join(',')}`) +
			type +
			shapes.join('') +
			base.slice(end)
		);
	}
	return (
		`<xml ${NAMESPACES}>` +
		`<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${blocks.join(',')}"/></o:shapelayout>` +
		SHAPE_TYPE +
		shapes.join('') +
		'</xml>'
	);
}
