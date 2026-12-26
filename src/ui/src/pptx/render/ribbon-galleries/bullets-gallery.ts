/**
 * Home > Bullets drop-down: PowerPoint's Bullet Library (None plus seven
 * character bullets), applied to every paragraph of the selected text-bearing
 * element through the ribbon's own list machinery (`list-library-apply.ts`).
 *
 * @module render/ribbon-galleries/bullets-gallery
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { describeTextRewrite, paragraphRewrite } from '../inspector/text-rewrite';
import type { RibbonGalleryModule } from './gallery-module';
import type {
	RibbonGalleryApplyResult,
	RibbonGalleryContext,
	RibbonGalleryDescriptor,
	RibbonGalleryItem,
} from './gallery-types';
import { applyBulletLibrary, hasBulletLibrary } from './list-library-apply';
import { BULLET_LIBRARY } from './list-library-catalog';
import { LIST_TILE, listTileSvg } from './list-preview-svg';

function textElement(ctx: RibbonGalleryContext): PptxElement | null {
	return ctx.element && hasTextProperties(ctx.element) ? ctx.element : null;
}

function build(ctx: RibbonGalleryContext): RibbonGalleryDescriptor {
	const element = textElement(ctx);
	const none: RibbonGalleryItem = {
		id: 'none',
		labelKey: 'pptx.gallery.bullets.none',
		label: 'None',
		previewSvg: listTileSvg(null),
		applied: element !== null && hasBulletLibrary(element, null),
	};
	return {
		id: 'bullets',
		labelKey: 'pptx.gallery.bullets.title',
		label: 'Bullets',
		disabled: element === null,
		sections: [
			{
				id: 'library',
				titleKey: 'pptx.gallery.bullets.library',
				title: 'Bullet Library',
				columns: 4,
				tileWidth: LIST_TILE.width,
				tileHeight: LIST_TILE.height,
				items: [
					none,
					...BULLET_LIBRARY.map((spec) => ({
						id: spec.key,
						labelKey: `pptx.gallery.bullets.${spec.key}`,
						label: spec.label,
						previewSvg: listTileSvg([spec.preview, spec.preview, spec.preview]),
						applied: element !== null && hasBulletLibrary(element, spec),
					})),
				],
			},
		],
	};
}

function apply(itemId: string, ctx: RibbonGalleryContext): RibbonGalleryApplyResult | null {
	const element = textElement(ctx);
	const spec = BULLET_LIBRARY.find((candidate) => candidate.key === itemId);
	if (!element || (!spec && itemId !== 'none')) {
		return null;
	}
	const bullet = spec ?? null;
	const rest = paragraphRewrite((other) => applyBulletLibrary(other, bullet));
	return {
		kind: 'element',
		elementId: element.id,
		patch: describeTextRewrite(applyBulletLibrary(element, bullet), rest),
	};
}

export const BULLETS_GALLERY: RibbonGalleryModule = { build, apply };
