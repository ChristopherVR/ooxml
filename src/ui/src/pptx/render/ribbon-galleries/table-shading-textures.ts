/**
 * Table Design > Shading > Texture: fill textures of our own (`ooxml-core/drawingml`), since
 * PowerPoint's are Microsoft's pictures. A pick is written as PowerPoint writes a texture: the
 * picture with an `a:tile` at 100% from the top left.
 *
 * @module render/ribbon-galleries/table-shading-textures
 */
import { TEXTURE_IDS, textureDataUrl, type TextureId } from 'ooxml-core/drawingml';
import type { PptxTableCellStyle } from 'ooxml-core/pptx';

import type { RibbonGallerySection } from './gallery-types';

const PREFIX = 'texture-';
const TILE = 24;

const label = (id: TextureId): string => id.charAt(0).toUpperCase() + id.slice(1);

export function shadingTextureSection(style: PptxTableCellStyle | undefined): RibbonGallerySection {
	const current = style?.backgroundImageFillTile ? style.backgroundImageFillData : undefined;
	return {
		id: 'textures',
		titleKey: 'pptx.gallery.tableDesign.shading.texture',
		title: 'Texture',
		columns: 8,
		tileWidth: TILE,
		tileHeight: TILE,
		items: TEXTURE_IDS.map((id) => ({
			id: `${PREFIX}${id}`,
			labelKey: `pptx.gallery.tableDesign.shading.texture.${id}`,
			label: label(id),
			previewSvg: `<svg xmlns="http://www.w3.org/2000/svg" width="${TILE}" height="${TILE}" viewBox="0 0 24 24" role="img" aria-hidden="true"><image width="24" height="24" href="${textureDataUrl(id)}"/><rect x="0.5" y="0.5" width="23" height="23" fill="none" stroke="currentColor" stroke-opacity="0.35"/></svg>`,
			applied: current === textureDataUrl(id),
		})),
	};
}

/** The cell fill of a picked texture tile; `undefined` for another id. */
export function shadingTextureFill(itemId: string): Partial<PptxTableCellStyle> | undefined {
	const id = TEXTURE_IDS.find((candidate) => `${PREFIX}${candidate}` === itemId);
	return id
		? {
				fillMode: 'image',
				backgroundImageFillData: textureDataUrl(id),
				backgroundImageFillTile: {
					tileOffsetX: 0,
					tileOffsetY: 0,
					tileScaleX: 1,
					tileScaleY: 1,
					tileFlip: 'none',
					tileAlignment: 'tl',
				},
			}
		: undefined;
}
