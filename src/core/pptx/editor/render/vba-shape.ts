import type { PptxElement } from 'ooxml-core/pptx';
import type { PresentationShapeChange } from '../../../vba/run/presentation-shapes';
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../../units/constants';
import { resolveXfrmEmu } from '../../core/utils/xfrm-emu-resolution';
import { canInteractWithElement } from './element-locks';

export { presentationFontRead, presentationFontPatch } from './vba-font';

function points(pixels: number, original?: number) {
	return resolveXfrmEmu(pixels, original, EMU_PER_PIXEL) / EMU_PER_POINT;
}

export function presentationShapeProperties(item: PptxElement) {
	return {
		Left: points(item.x, item.xEmu),
		Top: points(item.y, item.yEmu),
		Width: points(item.width, item.widthEmu),
		Height: points(item.height, item.heightEmu),
		Rotation: item.rotation ?? 0,
		HasChart: item.type === 'chart',
		HasTable: item.type === 'table',
		Visible: !item.hidden,
		AlternativeText: 'altText' in item ? (item.altText ?? '') : '',
		Title: 'title' in item && typeof item.title === 'string' ? item.title : '',
	};
}

/** Limit writes to the transforms and nonvisual fields supported by the slide writer.
 * A group's child transform and a connector's anchors need separate editing operations. */
export function presentationShapePatch(
	item: PptxElement,
	edit: PresentationShapeChange,
): Partial<PptxElement> | undefined {
	if (!canInteractWithElement(item, 'select')) return;
	if (
		![
			'text',
			'shape',
			'connector',
			'image',
			'picture',
			'chart',
			'table',
			'smartArt',
			'media',
			'ole',
			'group',
		].includes(item.type)
	)
		return;
	if (edit.member === 'Visible') return { hidden: !edit.value };
	if (item.type === 'group') return;
	const picture = item.type === 'image' || item.type === 'picture';
	if (edit.member === 'AlternativeText') return { altText: edit.value };
	if (edit.member === 'Title') return picture ? undefined : { title: edit.value };
	if (typeof edit.value !== 'number' || !Number.isFinite(edit.value)) return;
	if (!picture && item.type !== 'shape' && item.type !== 'text') return;
	if (edit.member === 'Rotation') {
		if (!canInteractWithElement(item, 'rotate')) return;
		const units = Math.round((edit.value % 360) * 60_000);
		return { rotation: ((units + 21_600_000) % 21_600_000) / 60_000 };
	}
	const emu = Math.round(edit.value * EMU_PER_POINT);
	const px = emu / EMU_PER_PIXEL;
	if (emu < -27_273_042_329_600 || emu > 27_273_042_316_900) return;
	if (edit.member === 'Left' || edit.member === 'Top') {
		if (!canInteractWithElement(item, 'move')) return;
		return edit.member === 'Left' ? { x: px, xEmu: emu } : { y: px, yEmu: emu };
	}
	if (
		edit.value < 0 ||
		!canInteractWithElement(item, 'resize') ||
		!canInteractWithElement(item, 'changeAspect')
	)
		return;
	return edit.member === 'Width' ? { width: px, widthEmu: emu } : { height: px, heightEmu: emu };
}
