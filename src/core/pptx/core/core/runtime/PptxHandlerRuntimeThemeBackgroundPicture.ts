import type { PptxImageEffects, PptxImageProperties, XmlObject } from '../../types';
import {
	hasBakeablePictureEffects,
	resolveBakedEffectSpec,
} from '../../utils/baked-picture-effects';
import { withThemePlaceholderColor } from '../../utils/theme-style-reference';
import { xmlAttrNumber, xmlChild, xmlHasChild, xmlPath } from '../../utils/xml-access';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeColorAndEffects';

/** The picture fill a part's `p:bgRef` selects from the theme's style matrices. */
interface ThemeBackgroundPicture {
	/** The `a:blipFill` entry as the theme part holds it (object tree). */
	blipFill: XmlObject;
	/** Its `r:embed`, a relationship of the theme part. */
	relId: string;
	/** Its `a:blip` colour effects, `phClr` resolved to the `bgRef` colour. */
	effects: PptxImageEffects | undefined;
	/** The theme part whose relationships `relId` names. */
	themePath: string | undefined;
}

/**
 * A background that follows the theme (`<p:bg><p:bgRef idx="1003">`) can select a picture fill
 * (`a:blipFill`) from the theme's `a:bgFillStyleLst`, as many built-in themes do, often
 * recoloured by an `a:duotone` of `phClr`. The picture is a relationship of the theme part, and
 * `phClr` is the `bgRef` colour (ECMA-376 §20.1.4.2.10, §19.3.1.2). The colour effects are
 * baked into the picture here, so the PDF export and every binding paint the same pixels from
 * `backgroundImage` without carrying the effects themselves.
 */
export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/**
	 * The visual properties of a background `a:blipFill`: crop, stretch or tile placement and the
	 * blip effects.
	 */
	protected readBlipFillImageProperties(blipFill: XmlObject): PptxImageProperties | undefined {
		const blip = xmlChild(blipFill, 'a:blip');
		if (!blip) {
			return undefined;
		}
		const properties: PptxImageProperties = {
			...this.readImageCropFromBlipFill(blipFill),
		};
		const imageEffects = this.extractImageEffects(blip);
		if (imageEffects) {
			properties.imageEffects = imageEffects;
		}

		// `<a:tile/>` with no attributes (all defaults: sx/sy=100%, tx/ty=0,
		// flip=none, algn=tl) is valid and fast-xml-parser represents it as
		// the empty string `''`, not `{}` (same trap as `<a:grayscl/>` in
		// image-color-effects.ts). `xmlChild` correctly returns `undefined`
		// for reading attributes off it, so presence must be tested with
		// `xmlHasChild` and the node itself defaulted to `{}` for reads.
		if (xmlHasChild(blipFill, 'a:tile')) {
			const tileNode = xmlChild(blipFill, 'a:tile') ?? {};
			const txRaw = Number.parseInt(String(tileNode['@_tx'] ?? ''), 10);
			const tyRaw = Number.parseInt(String(tileNode['@_ty'] ?? ''), 10);
			const sxRaw = Number.parseInt(String(tileNode['@_sx'] ?? ''), 10);
			const syRaw = Number.parseInt(String(tileNode['@_sy'] ?? ''), 10);
			properties.tileOffsetX = Number.isFinite(txRaw) ? txRaw / 9525 : 0;
			properties.tileOffsetY = Number.isFinite(tyRaw) ? tyRaw / 9525 : 0;
			properties.tileScaleX = Number.isFinite(sxRaw) ? sxRaw / 100000 : 1;
			properties.tileScaleY = Number.isFinite(syRaw) ? syRaw / 100000 : 1;
			const flip = String(tileNode['@_flip'] ?? 'none').trim();
			if (flip === 'x' || flip === 'y' || flip === 'xy' || flip === 'none') {
				properties.tileFlip = flip;
			}
			const alignment = String(tileNode['@_algn'] ?? 'tl').trim();
			if (alignment.length > 0) {
				properties.tileAlignment = alignment;
			}
		}

		return Object.keys(properties).length > 0 ? properties : undefined;
	}

	/**
	 * The theme picture a part's `p:bgRef` selects, or `undefined` when it selects any other fill.
	 * Read synchronously: the active theme state is the part's master's only until the next await.
	 */
	protected themeBackgroundPicture(
		partXml: XmlObject,
		rootElement: string,
	): ThemeBackgroundPicture | undefined {
		const bgRef = xmlPath(partXml, rootElement, 'p:cSld', 'p:bg', 'p:bgRef');
		const scheme = this.themeFormatScheme;
		if (!bgRef || !scheme) {
			return undefined;
		}
		const idx = xmlAttrNumber(bgRef, 'idx') ?? 0;
		const fillDef =
			idx >= 1001 && idx <= 1003
				? scheme.backgroundFillStyles[idx - 1001]
				: idx >= 1 && idx <= 999
					? scheme.fillStyles[idx - 1]
					: undefined;
		const fill = fillDef?.fill;
		const blipFill = fillDef?.rawNode as XmlObject | undefined;
		if (fillDef?.kind !== 'picture' || fill?.kind !== 'picture' || !fill.relId || !blipFill) {
			return undefined;
		}
		const placeholder = this.parseColor(bgRef);
		const read = () => this.extractImageEffects(xmlChild(blipFill, 'a:blip')) ?? undefined;
		return {
			blipFill,
			relId: fill.relId,
			effects: placeholder
				? withThemePlaceholderColor(this.themeColorMap, placeholder, read)
				: read(),
			themePath: this.activeThemePath(),
		};
	}

	/**
	 * The properties of a theme background picture as it is painted: its colour effects are in
	 * its pixels (see {@link loadThemeBackgroundPicture}), so only `a:alphaModFix` remains.
	 */
	protected themeBackgroundPictureProperties(
		partXml: XmlObject,
		rootElement: string,
	): PptxImageProperties | undefined {
		const picture = this.themeBackgroundPicture(partXml, rootElement);
		if (!picture) {
			return undefined;
		}
		const properties = this.readBlipFillImageProperties(picture.blipFill) ?? {};
		const effects = picture.effects;
		delete properties.imageEffects;
		if (effects && hasBakeablePictureEffects(effects)) {
			if (effects.alphaModFix !== undefined) {
				properties.imageEffects = { alphaModFix: effects.alphaModFix };
			}
		} else if (effects) {
			properties.imageEffects = effects;
		}
		return Object.keys(properties).length > 0 ? properties : undefined;
	}

	/**
	 * The URL of the theme picture a part's `p:bgRef` selects, its colour effects baked in; or
	 * `undefined` when there is none, or it cannot be read or recoloured (the `bgRef` colour the
	 * caller resolves is then what is painted, as before).
	 */
	protected async loadThemeBackgroundPicture(
		partXml: XmlObject,
		rootElement: string,
	): Promise<string | undefined> {
		const picture = this.themeBackgroundPicture(partXml, rootElement);
		if (!picture?.themePath) {
			return undefined;
		}
		const { themePath, relId, effects } = picture;
		if (!this.slideRelsMap.has(themePath)) {
			await this.loadPartRelationships(themePath);
		}
		const target = this.slideRelsMap.get(themePath)?.get(relId);
		if (!target || this.externalRelsMap.get(themePath)?.has(relId)) {
			// A linked theme picture is not fetched: theme parts are not a trusted source of URLs.
			return undefined;
		}
		const imagePath = this.resolveImagePath(themePath, target);
		if (!effects || !hasBakeablePictureEffects(effects)) {
			return this.getImageData(imagePath);
		}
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
			console.warn('Failed to recolour the theme background picture:', error);
		}
		this.imageDataCache.set(cacheKey, url);
		return url || undefined;
	}

	/**
	 * The theme part whose format scheme is active: the active master's, or the primary theme when
	 * the deck-wide scheme is active. `undefined` under any other scheme (a theme override).
	 */
	private activeThemePath(): string | undefined {
		const scheme = this.themeFormatScheme;
		for (const [masterPath, masterScheme] of this.masterThemeFormatSchemes) {
			if (masterScheme === scheme) {
				const themePath = this.masterThemePaths.get(masterPath);
				if (themePath) {
					return themePath;
				}
			}
		}
		if (scheme && scheme === this.globalThemeFormatSchemeSnapshot) {
			return this.masterThemePaths.values().next().value;
		}
		return undefined;
	}
}
