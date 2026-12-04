import type { PptxImageEffects, PptxImageProperties, XmlObject } from '../../types';
import {
	hasBakeablePictureEffects,
	resolveBakedEffectSpec,
} from '../../utils/baked-picture-effects';
import { xmlChild } from '../../utils/xml-access';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeColorAndEffects';

/**
 * Background pictures with colour effects (`a:duotone`, `a:grayscl`, `a:clrChange`, `a:lum`, ...)
 * are recoloured when the deck loads: the effects are baked into a PNG that becomes the part's
 * `backgroundImage`, so the PDF export and every binding paint the same pixels without carrying
 * the effects themselves (only React draws a background picture through the picture effect
 * filters). The part XML is not touched: an unchanged background is saved from its authored
 * `p:bg`, with the original picture and effects (`PptxSlideBackgroundBuilder`).
 */
export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/** The `a:blipFill` nodes of a part's own `p:bgPr` whose colour effects were baked. */
	private readonly bakedBackgroundBlipFills = new WeakSet<XmlObject>();

	/**
	 * The URL of a PNG of the picture at `imagePath` with the colour effects of `effects` baked
	 * in, or `undefined` when it cannot be read, decoded or recoloured. Cached per picture and
	 * effect, and the decoder loads only when a picture needs it.
	 */
	protected async bakedPictureUrl(
		imagePath: string,
		effects: PptxImageEffects,
	): Promise<string | undefined> {
		const cacheKey = `${imagePath}\u0000baked\u0000${JSON.stringify(resolveBakedEffectSpec(effects) ?? null)}`;
		const cached = this.imageDataCache.get(cacheKey);
		if (cached !== undefined) {
			return cached || undefined;
		}
		let url = '';
		try {
			const bytes = await this.zip.file(imagePath)?.async('uint8array');
			if (bytes) {
				const { bakePictureColorEffects } = await import('../../utils/bake-picture-bytes');
				const png = await bakePictureColorEffects(bytes, effects);
				if (png) {
					url = this.createImageUrl(png.slice().buffer as ArrayBuffer, 'image/png');
				}
			}
		} catch (error) {
			console.warn('Failed to recolour a background picture:', error);
		}
		this.imageDataCache.set(cacheKey, url);
		return url || undefined;
	}

	/**
	 * The URL a part's own background picture (`p:bgPr/a:blipFill`, its picture at `imagePath`) is
	 * painted from: recoloured by its colour effects when it has any and they can be baked, the
	 * picture itself otherwise (React then still applies the effects, as before).
	 */
	protected async loadOwnBackgroundPicture(
		blipFill: XmlObject,
		imagePath: string,
	): Promise<string | undefined> {
		const effects = this.extractImageEffects(xmlChild(blipFill, 'a:blip')) ?? undefined;
		if (effects && hasBakeablePictureEffects(effects)) {
			const baked = await this.bakedPictureUrl(imagePath, effects);
			if (baked) {
				this.bakedBackgroundBlipFills.add(blipFill);
				return baked;
			}
		}
		return this.getImageData(imagePath);
	}

	/**
	 * `properties` as a background picture whose colour effects are in its pixels is painted:
	 * with only `a:alphaModFix`, which is not a colour effect, left for the renderer. Unchanged
	 * when the picture of `blipFill` was not baked, so the effects are applied exactly once.
	 */
	protected withoutBakedColorEffects(
		blipFill: XmlObject,
		properties: PptxImageProperties | undefined,
	): PptxImageProperties | undefined {
		if (!properties?.imageEffects || !this.bakedBackgroundBlipFills.has(blipFill)) {
			return properties;
		}
		return keepOnlyAlpha(properties);
	}
}

/** `properties` with every image effect but `a:alphaModFix` removed. */
export function keepOnlyAlpha(properties: PptxImageProperties): PptxImageProperties | undefined {
	const { imageEffects, ...rest } = properties;
	const result: PptxImageProperties = { ...rest };
	if (imageEffects?.alphaModFix !== undefined) {
		result.imageEffects = {
			alphaModFix: imageEffects.alphaModFix,
			...(imageEffects.alphaModFixRawXml !== undefined && {
				alphaModFixRawXml: imageEffects.alphaModFixRawXml,
			}),
		};
	}
	return Object.keys(result).length > 0 ? result : undefined;
}
