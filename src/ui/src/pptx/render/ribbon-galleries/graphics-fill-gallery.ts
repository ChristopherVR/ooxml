import { themeColorRefFromColorChoice, themeColorRefToSolidFill } from 'ooxml-core/pptx';
import type { PptxElement, PptxImageEffects, XmlObject } from 'ooxml-core/pptx';

import {
	colourGalleryFooter,
	colourGallerySections,
	resolveColourGalleryPick,
} from './gallery-colour-sections';
import type { ColourGalleryCurrent, ColourGalleryPick } from './gallery-colour-sections';
import type { RibbonGalleryModule } from './gallery-module';
import { adjustGalleryModule, mergeImageEffects, pictureEffects } from './picture-adjust-gallery';

function eligible(element: PptxElement | null): boolean {
	return (
		(element?.type === 'image' || element?.type === 'picture') &&
		Boolean(element.svgData || element.svgPath)
	);
}

/** No Recolor, above the colours. */
const gallery = adjustGalleryModule(
	'graphicsFill',
	'pptx.gallery.graphicsFill',
	'Graphics Fill',
	() => [
		{
			id: 'fill',
			columns: 1,
			presets: [
				{
					id: 'original',
					labelKey: 'pptx.gallery.pictureColor.recolorNone',
					label: 'No Recolor',
					changes: () => ({ clrRepl: undefined }),
					applied: (effects) => !effects.clrRepl,
					preview: {},
				},
			],
		},
	],
);

function currentFill({ clrRepl }: PptxImageEffects): ColourGalleryCurrent | undefined {
	return (
		clrRepl && {
			hex: clrRepl.color,
			ref: themeColorRefFromColorChoice(clrRepl.rawXml as XmlObject | undefined),
		}
	);
}

/** The effect of a pick. A theme colour is stored as such, so the icon follows a new theme. */
function colourReplace({ hex, ref }: ColourGalleryPick): NonNullable<PptxImageEffects['clrRepl']> {
	return { color: hex, ...(ref && { rawXml: themeColorRefToSolidFill(ref) }) };
}

export const GRAPHICS_FILL_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		const view = gallery.build(ctx);
		if (!ctx.element || !eligible(ctx.element)) return { ...view, disabled: true, sections: [] };
		const current = currentFill(pictureEffects(ctx.element));
		return {
			...view,
			sections: [...view.sections, ...colourGallerySections(ctx, current)],
			footer: colourGalleryFooter(
				'pptx.gallery.tableDesign.shading.moreColors',
				'More Fill Colors...',
				current?.hex,
			),
		};
	},
	apply(id, ctx, action) {
		if (!ctx.element || !eligible(ctx.element)) return null;
		if (id === 'original') return gallery.apply(id, ctx);
		const picked = resolveColourGalleryPick(id, ctx, action);
		if (!picked) return null;
		return {
			kind: 'element',
			elementId: ctx.element.id,
			patch: {
				imageEffects: mergeImageEffects(pictureEffects(ctx.element), {
					clrRepl: colourReplace(picked),
				}),
			} as Partial<PptxElement>,
		};
	},
};
