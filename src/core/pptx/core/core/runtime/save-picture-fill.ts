/**
 * Picture fills and picture layout of NEW elements: the `a:blipFill` of a
 * shape filled with a picture (`ShapeStyle.fillMode === 'image'`), and the
 * `a:tile` / `a:stretch/a:fillRect` of a new picture.
 *
 * The `a:blipFill` itself is built by the shared DrawingML picture-fill
 * writer (`drawingFillXml`, `applyPictureLayout`), which owns the attribute
 * forms and the range checks, and is then turned into this area's XML object
 * form. Loaded pictures keep their authored blip and may update only its
 * placement: the tile, the stretch insets, or a switch between them.
 *
 * @module save-picture-fill
 */

import { parseOoxmlPercent } from '../../../../color/color-primitives';
import type { DrawingPictureLayout } from '../../../../drawingml/picture-layout';
import { drawingFillXml } from '../../../../drawingml/write-fill';
import type { PptxImageLayout, ShapeStyle, XmlObject } from '../../types';
import { ensureXmlChild, xmlChild, xmlHasChild } from '../../utils/xml-access';
import { clearWrittenFillChoice, fillChoiceChildren, setFillChoice } from './fill-choice-group';
import { fillMatchesInheritedGroupFill } from './save-group-fill';

/** What the writers need from the save runtime. */
export interface PictureFillSaveContext {
	/** EMU per CSS pixel (9525). */
	readonly emuPerPx: number;
	/** Parse an XML string into this area's XML object form. */
	parse(xml: string): XmlObject;
	/**
	 * Add `dataUrl` as a media part of the slide; its relationship id, or `undefined`. `current` is
	 * the relationship the fill has now, returned when it already holds this picture.
	 */
	embed(dataUrl: string, current?: string): string | undefined;
	/** Report a compatibility warning for the element being saved. */
	warn(code: string, message: string): void;
}

const has = (value: unknown): boolean => value !== undefined;

/**
 * The shared writer's layout for the model's fields, or `undefined` when
 * they say nothing (the default stretch over the whole frame). Tile fields
 * win over the fill rectangle, as on load.
 */
export function drawingPictureLayout(
	layout: PptxImageLayout,
	emuPerPx: number,
): DrawingPictureLayout | undefined {
	const offset = (px: number | undefined) =>
		px === undefined ? undefined : Math.round(px * emuPerPx);
	if (
		[
			layout.tileOffsetX,
			layout.tileOffsetY,
			layout.tileScaleX,
			layout.tileScaleY,
			layout.tileFlip,
			layout.tileAlignment,
		].some(has)
	) {
		const tile: NonNullable<DrawingPictureLayout['tile']> = {};
		const offsetX = offset(layout.tileOffsetX);
		const offsetY = offset(layout.tileOffsetY);
		if (offsetX !== undefined) tile.offsetXEmu = offsetX;
		if (offsetY !== undefined) tile.offsetYEmu = offsetY;
		if (layout.tileScaleX !== undefined) tile.scaleX = layout.tileScaleX;
		if (layout.tileScaleY !== undefined) tile.scaleY = layout.tileScaleY;
		if (layout.tileFlip !== undefined) tile.flip = layout.tileFlip;
		if (layout.tileAlignment !== undefined) tile.alignment = layout.tileAlignment;
		return { tile };
	}
	if (
		[layout.fillRectLeft, layout.fillRectTop, layout.fillRectRight, layout.fillRectBottom].some(has)
	) {
		return {
			fillRect: {
				l: layout.fillRectLeft ?? 0,
				t: layout.fillRectTop ?? 0,
				r: layout.fillRectRight ?? 0,
				b: layout.fillRectBottom ?? 0,
			},
		};
	}
	return undefined;
}

/**
 * `a:blipFill` for relationship `relId`, written by the shared DrawingML
 * writer.
 *
 * @throws RangeError from the shared writer for a layout value the file
 *   cannot hold (a scale at or below 0, an unknown alignment or flip).
 */
function blipFillXml(
	relId: string,
	layout: DrawingPictureLayout,
	parse: PictureFillSaveContext['parse'],
): XmlObject {
	const xml = drawingFillXml({ kind: 'picture', relId, layout }) ?? '';
	const node = parse(xml)['a:blipFill'] as XmlObject;
	delete node['@_xmlns:a'];
	delete node['@_xmlns:r'];
	return node;
}

/** The model's layout, or the default stretch with a warning when the file cannot hold it. */
function checkedBlipFill(
	relId: string,
	layout: DrawingPictureLayout,
	ctx: PictureFillSaveContext,
): XmlObject {
	try {
		return blipFillXml(relId, layout, ctx.parse);
	} catch (error) {
		if (!(error instanceof RangeError)) {
			throw error;
		}
		ctx.warn(
			'SAVE_PICTURE_LAYOUT_INVALID',
			`Picture tile or fill rectangle could not be written (${error.message}); the picture is stretched over its frame instead.`,
		);
		const { rotWithShape } = layout;
		return blipFillXml(relId, rotWithShape === undefined ? {} : { rotWithShape }, ctx.parse);
	}
}

/**
 * Write the `a:blipFill` of a shape filled with a picture in the editor, embedding
 * the picture as a media part of the slide unless the fill an earlier save wrote holds it. A picture that cannot be
 * embedded (not a data URL) leaves the shape unfilled with a warning.
 * `rotWithShape` defaults to `1`, as PowerPoint writes picture fills.
 */
export function writeNewShapePictureFill(
	spPr: XmlObject,
	style: ShapeStyle,
	ctx: PictureFillSaveContext,
): void {
	const current = xmlChild(xmlChild(spPr, 'a:blipFill'), 'a:blip')?.['@_r:embed'];
	const relId = style.fillImageUrl
		? ctx.embed(style.fillImageUrl, typeof current === 'string' ? current : undefined)
		: undefined;
	if (!relId) {
		ctx.warn(
			'SAVE_SHAPE_PICTURE_FILL_UNSUPPORTED',
			'Shape picture fill could not be embedded (it needs a data: URL); the shape was saved without a fill.',
		);
		return;
	}
	const layout: DrawingPictureLayout = {
		...shapePictureFillLayout(style, ctx.emuPerPx),
		rotWithShape: style.fillImageRotWithShape ?? true,
	};
	setFillChoice(spPr, 'a:blipFill', checkedBlipFill(relId, layout, ctx));
}

/** A short stand-in for a picture URL: a change detector, not a security measure. */
export function pictureFingerprint(url: string): string {
	let hash = 0x811c9dc5;
	for (let i = 0; i < url.length; i++) hash = Math.imul(hash ^ url.charCodeAt(i), 0x01000193);
	return `${url.length.toString(36)}-${(hash >>> 0).toString(36)}`;
}

/** Whether `style` still paints the picture the shape's layout or master placeholder gave it. */
function paintsInheritedPicture(style: ShapeStyle): boolean {
	const inherited = style.inheritedFillImage;
	return (
		inherited?.fingerprint !== undefined &&
		style.fillMode === 'image' &&
		style.fillImageUrl !== undefined &&
		style.fillImageMode === inherited.fillImageMode &&
		style.fillImageLayout === undefined &&
		pictureFingerprint(style.fillImageUrl) === inherited.fingerprint
	);
}

/**
 * Take back the fill an earlier save wrote on a shape that undo returned to the one it inherits: a
 * group child authored `<a:grpFill/>` gets it back, and a placeholder painted by its layout's
 * picture has no fill again. A child that came with a fill of its own keeps it, even one equal to
 * its group's.
 */
export function restoreInheritedFill(
	spPr: XmlObject,
	style: ShapeStyle,
	inheritedGroupFill?: ShapeStyle,
): void {
	if (style.useBackgroundFill) {
		return;
	}
	if (style.inheritsGroupFill && fillMatchesInheritedGroupFill(style, inheritedGroupFill)) {
		setFillChoice(spPr, 'a:grpFill', {});
	} else if (paintsInheritedPicture(style)) {
		clearWrittenFillChoice(spPr);
	}
}

/**
 * Whether a loaded shape's picture fill is an edit to save: the model paints a
 * picture the shape did not load with. A placeholder still painted by its
 * layout's picture (`inheritedFillImage`) keeps its `spPr` as it is, and a
 * group child still painted by its group's picture keeps `a:grpFill`.
 *
 * A shape with a picture fill of its own loads as a picture element, so an
 * `a:blipFill` here is one an earlier save of this session wrote: it is
 * written again from the model, which holds all of it.
 *
 * A slide a released client put in a shared room has no `inheritedFillImage`.
 * There a placeholder without a fill of its own, whose layout or master
 * placeholder has a picture (`layoutHasPicture`), is left alone.
 */
export function isSwitchedToPictureFill(
	shape: XmlObject,
	style: ShapeStyle,
	inheritedGroupFill?: ShapeStyle,
	layoutHasPicture?: () => boolean,
): boolean {
	const spPr = xmlChild(shape, 'p:spPr');
	if (style.fillMode !== 'image' || !style.fillImageUrl || style.useBackgroundFill) {
		return false;
	}
	if (xmlHasChild(spPr, 'a:grpFill') && fillMatchesInheritedGroupFill(style, inheritedGroupFill)) {
		return false;
	}
	if (
		!style.inheritedFillImage &&
		fillChoiceChildren(spPr ?? {}).length === 0 &&
		layoutHasPicture?.()
	) {
		return false;
	}
	// The loader never resolves a theme picture to a URL, so any other one was given in the editor.
	return !paintsInheritedPicture(style);
}

/**
 * Drop the `a:blipFill` an earlier save wrote on a shape that undo or an edit
 * took the picture from. The fill writer then adds the fill it has now, or
 * none when the shape never had one.
 */
export function dropRemovedPictureFill(spPr: XmlObject, style: ShapeStyle): void {
	if (style.fillMode !== 'image' && !style.useBackgroundFill) {
		delete spPr['a:blipFill'];
	}
}

const TILE_KEYS = [
	'tileOffsetX',
	'tileOffsetY',
	'tileScaleX',
	'tileScaleY',
	'tileFlip',
	'tileAlignment',
] as const satisfies readonly (keyof PptxImageLayout)[];

/** The fields of `layout` named by `keys`. */
function pickLayout(
	layout: PptxImageLayout,
	keys: readonly (keyof PptxImageLayout)[],
): PptxImageLayout {
	const out: Record<string, unknown> = {};
	for (const key of keys) {
		if (layout[key] !== undefined) out[key] = layout[key];
	}
	return out as PptxImageLayout;
}

/**
 * The layout a shape's picture fill saves with: a tiled fill writes `a:tile`
 * from its tile fields (plain `<a:tile/>` without any); otherwise the fields
 * decide, as for a new picture. Switching to Stretch in the Fill section drops
 * the tile fields (`pictureFillModeChange`), so a stretched fill holds only its
 * fill rectangle; a tile left in a stretched model is still written or, when
 * invalid, reported.
 */
export function shapePictureFillLayout(
	style: Pick<ShapeStyle, 'fillImageMode' | 'fillImageLayout'>,
	emuPerPx: number,
): DrawingPictureLayout | undefined {
	const layout = style.fillImageLayout ?? {};
	if (style.fillImageMode === 'tile') {
		return drawingPictureLayout(pickLayout(layout, TILE_KEYS), emuPerPx) ?? { tile: {} };
	}
	return drawingPictureLayout(layout, emuPerPx);
}

/**
 * Replace the default `a:stretch` of a new picture's `p:blipFill` with the
 * tile or fill rectangle its model asks for. Nothing changes without one.
 */
export function applyNewPictureLayout(
	blipFill: XmlObject,
	layout: PptxImageLayout,
	ctx: PictureFillSaveContext,
): void {
	const drawingLayout = drawingPictureLayout(layout, ctx.emuPerPx);
	const relId = (blipFill['a:blip'] as XmlObject | undefined)?.['@_r:embed'];
	if (!drawingLayout || typeof relId !== 'string') {
		return;
	}
	const built = checkedBlipFill(relId, drawingLayout, ctx);
	delete blipFill['a:stretch'];
	delete blipFill['a:tile'];
	for (const key of ['a:tile', 'a:stretch']) {
		if (built[key] !== undefined) {
			blipFill[key] = built[key];
		}
	}
}

/** The `a:fillRect` attributes and the model fields they load into. */
const FILL_RECT_SIDES = [
	['@_l', 'fillRectLeft'],
	['@_t', 'fillRectTop'],
	['@_r', 'fillRectRight'],
	['@_b', 'fillRectBottom'],
] as const satisfies readonly (readonly [string, keyof PptxImageLayout])[];

/** Whether the model's stretch insets are still the ones `blipFill` holds; a missing one is 0. */
function sameFillRect(blipFill: XmlObject, layout: PptxImageLayout): boolean {
	const source = xmlChild(xmlChild(blipFill, 'a:stretch'), 'a:fillRect');
	const units = (fraction: number | undefined) => Math.round((fraction ?? 0) * 100_000);
	return FILL_RECT_SIDES.every(([attribute, field]) => {
		const authored = parseOoxmlPercent(source?.[attribute]);
		// The loader bounds an inset to ten frames, so a larger authored one still matches.
		const loaded = authored === undefined ? 0 : Math.max(-10, Math.min(10, authored));
		return units(loaded) === units(layout[field]);
	});
}

/** What an `a:tile` attribute means when it is left out. */
const TILE_DEFAULTS: Record<string, string> = {
	'@_tx': '0',
	'@_ty': '0',
	'@_sx': '100000',
	'@_sy': '100000',
	'@_flip': 'none',
	'@_algn': 'tl',
};

/** Write edited attributes onto the source `a:tile`, keeping the spelling of unchanged ones. */
function updateTile(sourceTile: XmlObject, patch: XmlObject): void {
	for (const key of ['@_tx', '@_ty', '@_sx', '@_sy', '@_flip', '@_algn'] as const) {
		const next = patch[key];
		if (next === undefined) continue;
		const before = sourceTile[key];
		// A default the file leaves out is what a bare tile loads as, not an edit.
		if (before === undefined && String(next) === TILE_DEFAULTS[key]) continue;
		// Preserve the original spelling when the value visible to the
		// picture parser is unchanged, including strict percentage syntax.
		const same =
			key === '@_flip' || key === '@_algn'
				? before === next
				: Number.parseInt(String(before), 10) === Number(next);
		if (!same) sourceTile[key] = next;
	}
}

/**
 * Whether a bare `a:tile` meets a layout without a single placement field. Before a bare tile was
 * read as tiled its picture was loaded that way, and a room can still hold it; a switch to stretch
 * leaves its fields behind, cleared or as insets of 0.
 */
function saysNothing(blipFill: XmlObject, layout: PptxImageLayout): boolean {
	const tile = xmlChild(blipFill, 'a:tile');
	const placed = ['@_tx', '@_ty', '@_sx', '@_sy', '@_algn', '@_flip'].some((key) => tile?.[key]);
	return (
		!placed &&
		![...TILE_KEYS, ...FILL_RECT_SIDES.map(([, field]) => field)].some((key) => key in layout)
	);
}

/**
 * Save the tile or stretch insets of a loaded picture (or picture-filled shape) that an edit
 * changed, or its switch between the two. The blip, the crop and an unedited placement stay as
 * they were written.
 */
export function applyExistingPictureLayout(
	blipFill: XmlObject | undefined,
	layout: PptxImageLayout,
	ctx: PictureFillSaveContext,
): void {
	if (!blipFill) return;
	const wanted = drawingPictureLayout(layout, ctx.emuPerPx);
	const tiled = xmlHasChild(blipFill, 'a:tile');
	if (!wanted?.tile && !tiled && sameFillRect(blipFill, layout)) return;
	if (tiled && !wanted && saysNothing(blipFill, layout)) return;

	let built: XmlObject;
	try {
		// Only the placement is taken from this fill, never its blip.
		built = blipFillXml('rId1', wanted ?? {}, ctx.parse);
	} catch (error) {
		if (!(error instanceof RangeError)) throw error;
		ctx.warn(
			'SAVE_PICTURE_LAYOUT_INVALID',
			`Picture placement could not be written (${error.message}); its original placement was kept.`,
		);
		return;
	}
	const sourceTile = wanted?.tile && ensureXmlChild(blipFill, 'a:tile');
	const patch = xmlChild(built, 'a:tile');
	if (sourceTile && patch) {
		updateTile(sourceTile, patch);
		return;
	}
	delete blipFill['a:tile'];
	delete blipFill['a:stretch'];
	for (const key of ['a:tile', 'a:stretch']) {
		if (built[key] !== undefined) blipFill[key] = built[key];
	}
}
