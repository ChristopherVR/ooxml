import type { PptxSlide, XmlObject } from '../../types';
import { backgroundRefNode, backgroundStyleRefIsCurrent } from '../../utils/background-style-ref';
import { BLIP_FILL_ORDER, reorderObjectKeys } from '../../utils/xml-reorder';
import type { AuthoredSlideBackground } from '../runtime/authored-slide-background';
import {
	key as backgroundColorKey,
	slideBackgroundIsPurelyInherited,
} from '../runtime/authored-slide-background';
import type { PptxSaveState } from './PptxSaveSessionBuilder';
import type { IPptxSlideRelationshipRegistry } from './PptxSlideRelationshipRegistry';

export interface PptxSlideBackgroundBuilderInput {
	slideNode: XmlObject;
	slide: PptxSlide;
	saveState: PptxSaveState;
	relationshipRegistry: IPptxSlideRelationshipRegistry;
	slideImageRelationshipType: string;
	/**
	 * Resolve a background-image URL to bytes. Handles `data:` URLs
	 * synchronously and fetches `blob:`/`http(s)://`/`pptx-resource://`
	 * asynchronously (same resolver the picture/media embedding uses), so a
	 * freshly applied background whose URL is not a data URL is embedded as a
	 * real media part rather than silently dropped.
	 */
	resolveImageToBytes: (url: string) => Promise<{ bytes: Uint8Array; extension: string } | null>;
	/** Optional sink for a "could not embed background" compatibility warning. */
	reportUnsupportedBackground?: (imageUrl: string) => void;
	/**
	 * The slide's gradient as an `a:gradFill` node, built by the shape
	 * gradient writer from `PptxSlide.backgroundGradientFill`, or `undefined`
	 * when the slide has no structured gradient matching its CSS one.
	 */
	buildBackgroundGradientFill?: () => XmlObject | undefined;
	/** Optional sink for a "gradient-only background could not be written" warning. */
	reportUnsupportedGradient?: () => void;
	/**
	 * What the loader recorded about this slide's `<p:bg>`: whether the slide
	 * authored one at all, and what the inheritance chain resolved to. Omitted
	 * for slides this handler never parsed (SDK-built decks), where the flat
	 * values on the model are the only description available.
	 */
	authoredBackground?: AuthoredSlideBackground | undefined;
	/**
	 * Resolve a snapshot's picture against the current slide relationships.
	 * Returns false when its main picture no longer has a relationship.
	 */
	bindBackgroundImages?: (props: XmlObject) => boolean;
	/**
	 * Whether the picture fill in `props` names a picture of this slide. Asked for a slide the
	 * handler never loaded, whose XML may carry the relationship ids of the slide it came from.
	 */
	ownsBackgroundImage?: (props: XmlObject) => boolean;
}

export interface IPptxSlideBackgroundBuilder {
	applyBackground(init: PptxSlideBackgroundBuilderInput): Promise<void>;
}

export class PptxSlideBackgroundBuilder implements IPptxSlideBackgroundBuilder {
	public async applyBackground(init: PptxSlideBackgroundBuilderInput): Promise<void> {
		const hasBackgroundColor =
			typeof init.slide.backgroundColor === 'string' &&
			init.slide.backgroundColor.length > 0 &&
			init.slide.backgroundColor !== 'transparent';
		const rawBackgroundImage =
			typeof init.slide.backgroundImage === 'string' ? init.slide.backgroundImage : '';
		const hasBackgroundImage = rawBackgroundImage.length > 0;
		const hasDataUrlBackgroundImage = hasBackgroundImage && rawBackgroundImage.startsWith('data:');
		const hasBackgroundGradient =
			typeof init.slide.backgroundGradient === 'string' && init.slide.backgroundGradient.length > 0;

		const cSld = (init.slideNode['p:cSld'] || {}) as XmlObject;

		// A theme background style (Design > Background Styles) or an explicitly chosen solid colour
		// the slide still shows: write the reference itself, no `p:bg` for "follow master", or the
		// literal solid fill even when its colour matches the layout behind an unseen linked picture.
		const styleRef = init.slide.backgroundStyleRef;
		if (styleRef && backgroundStyleRefIsCurrent(styleRef, init.slide)) {
			if (styleRef.kind === 'inherit') {
				delete cSld['p:bg'];
				init.slideNode['p:cSld'] = cSld;
				return;
			}
			if (styleRef.kind === 'solid' && hasBackgroundColor) {
				const hex = init.slide.backgroundColor!.replace('#', '').toUpperCase();
				cSld['p:bg'] = {
					'p:bgPr': {
						'a:solidFill': { 'a:srgbClr': { '@_val': hex } },
						'a:effectLst': {},
					},
				};
				this.reorderCSldBgFirst(cSld, cSld['p:bg'] as XmlObject);
				init.slideNode['p:cSld'] = cSld;
				return;
			}
			if (styleRef.idx !== undefined && styleRef.scheme) {
				cSld['p:bg'] = backgroundRefNode(styleRef.idx, styleRef.scheme);
				this.reorderCSldBgFirst(cSld, cSld['p:bg'] as XmlObject);
				init.slideNode['p:cSld'] = cSld;
				return;
			}
		}

		// A slide that authored no `<p:bg>` is SHOWING its layout's or master's,
		// and the loader put that resolved value on the model so something could
		// be painted. Writing it back would emit a slide-level background, which
		// outranks both: on a plain deck every slide gained
		// `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/>…` on the first
		// save, and the themed or picture background it was inheriting was gone
		// for good. Leave the part exactly as authored instead.
		if (slideBackgroundIsPurelyInherited(init.authoredBackground, init.slide)) {
			// The slide can be back at what it shows without a background of its own after a save
			// wrote one. A background that was read but shows nothing here goes back as it was.
			const { rawBgPr, rawBgRef } = init.authoredBackground ?? {};
			const own = structuredClone(rawBgPr ?? rawBgRef);
			if (!own) {
				delete cSld['p:bg'];
			} else if (!rawBgPr || (init.bindBackgroundImages?.(own) ?? true)) {
				const bg: XmlObject = { ...(cSld['p:bg'] as XmlObject | undefined) };
				delete bg['p:bgPr'];
				delete bg['p:bgRef'];
				bg[rawBgPr ? 'p:bgPr' : 'p:bgRef'] = own;
				cSld['p:bg'] = bg;
				this.reorderCSldBgFirst(cSld, bg);
				init.slideNode['p:cSld'] = cSld;
			}
			return;
		}

		if (!(hasBackgroundColor || hasBackgroundImage || hasBackgroundGradient)) {
			delete cSld['p:bg'];
			init.slideNode['p:cSld'] = cSld;
			return;
		}

		// When the slide already has a blipFill-based background (rId-referenced
		// image) preserve the raw <p:bg> XML unless the slide model provides
		// a fresh data-URL image to replace it. This round-trips all original
		// metadata (dpi, rotWithShape, srcRect, stretch/fillRect tile/alignment
		// coordinates, a:lum, …) that the model does not carry, and — critically
		// — avoids emitting a schema-invalid <p:bgPr><a:effectLst/></p:bgPr>
		// with no preceding fill when the source uses an rId-referenced image
		// rather than a data URL.
		//
		// backgroundColor / backgroundGradient frequently come from layout or
		// master fallbacks in the loader (see PptxSlideLoaderService), so their
		// presence alone must not clobber a slide-level blipFill. We only
		// regenerate on a data-URL image (a direct override), OR when the
		// model's `backgroundImage` no longer matches what was authored at load.
		// A data URL the loader itself produced (runtimes without Blob URLs, or
		// the picture recoloured by its colour effects at load) is the authored
		// image, not an override, so for a parsed slide only a change counts.
		// The latter catches an explicit removal (e.g. the inspector's "remove
		// background image" button, which only clears `backgroundImage` and
		// leaves whatever fallback `backgroundColor` the loader resolved
		// untouched): the field goes to '' without ever producing a data URL, so
		// it previously fell through this guard unnoticed and the stale image
		// kept rendering after save, because nothing distinguished "empty
		// because never touched" from "empty because the user cleared it".
		let existingBg = cSld['p:bg'] as XmlObject | undefined;
		const existingBgPr = existingBg?.['p:bgPr'] as XmlObject | undefined;
		const existingBlipFill = existingBgPr?.['a:blipFill'] as XmlObject | undefined;
		// A slide brought from another deck, or copied without its relationships, names a picture
		// that is not there. Keep where the picture is placed, and embed the model's own image.
		const foreignPicture =
			init.authoredBackground === undefined &&
			existingBgPr !== undefined &&
			existingBlipFill !== undefined &&
			init.ownsBackgroundImage?.(existingBgPr) === false;
		if (foreignPicture) existingBg = undefined;
		const existingHasBlipFill = existingBlipFill !== undefined && !foreignPicture;
		const backgroundImageUnchangedFromAuthored =
			init.authoredBackground === undefined ||
			rawBackgroundImage === (init.authoredBackground.image ?? '');
		const backgroundImageIsOverride =
			hasDataUrlBackgroundImage && init.authoredBackground === undefined;
		// Whether colour/gradient have moved since load. Computed once so the
		// guards below agree on what "unchanged" means.
		const backgroundColorUnchangedFromAuthored =
			init.authoredBackground !== undefined &&
			backgroundColorKey(init.slide.backgroundColor) ===
				backgroundColorKey(init.authoredBackground.color);
		const backgroundGradientUnchangedFromAuthored =
			init.authoredBackground !== undefined &&
			(init.slide.backgroundGradient ?? '') === (init.authoredBackground.gradient ?? '');
		// A picture that is not shown here (a linked one, or one whose file is missing) has no image
		// on the model, so choosing a colour or a gradient over it leaves the image as it was.
		const paintedOverUnseenPicture =
			init.authoredBackground !== undefined &&
			!hasBackgroundImage &&
			!(backgroundColorUnchangedFromAuthored && backgroundGradientUnchangedFromAuthored);
		// A previous save can have changed or cleared the cached blip. Restore the loaded
		// relationship and effects, not the replacement currently in the slide XML.
		const originalPicture = init.authoredBackground?.rawBgPr;
		// When the loaded picture cannot be bound again, neither copy of its XML is usable.
		// Embed the model's image below instead of writing an empty blip.
		let pictureBound = true;
		if (
			hasBackgroundImage &&
			backgroundImageUnchangedFromAuthored &&
			originalPicture?.['a:blipFill']
		) {
			const props = structuredClone(originalPicture);
			pictureBound = init.bindBackgroundImages?.(props) ?? true;
			if (pictureBound) {
				const bg: XmlObject = { ...existingBg, 'p:bgPr': props };
				delete bg['p:bgRef'];
				cSld['p:bg'] = bg;
				this.reorderCSldBgFirst(cSld, bg);
				init.slideNode['p:cSld'] = cSld;
				return;
			}
		}
		if (
			pictureBound &&
			!backgroundImageIsOverride &&
			existingHasBlipFill &&
			backgroundImageUnchangedFromAuthored &&
			!paintedOverUnseenPicture
		) {
			// OOXML CT_CommonSlideData requires child order: bg, spTree, ...
			// Reorder cSld so p:bg comes first while preserving the raw node.
			this.reorderCSldBgFirst(cSld, existingBg!);
			init.slideNode['p:cSld'] = cSld;
			return;
		}

		// A slide-authored `<p:bgRef idx="..."><a:schemeClr .../></p:bgRef>`
		// (a theme-referenced background, CT_Background's OTHER choice besides
		// `p:bgPr`) that has not changed since load: restore the snapshot
		// verbatim instead of falling through to the solid-fill rebuild below,
		// which replaced the theme reference with a literal
		// `<p:bgPr><a:solidFill><a:srgbClr .../></a:solidFill></p:bgPr>` on
		// every save and severed the slide from later theme changes.
		// `master-save-helpers.applyBackgroundColorToCSld` guards the same
		// choice one level up, for a layout or master. The reference can
		// select a theme picture, which the loader recolours into a data URL
		// where a runtime has no Blob URLs: that image is the authored one,
		// not a replacement, so only a change from it counts.
		const authoredBgRefSnapshot = init.authoredBackground?.rawBgRef;
		if (
			authoredBgRefSnapshot !== undefined &&
			backgroundImageUnchangedFromAuthored &&
			backgroundColorUnchangedFromAuthored &&
			backgroundGradientUnchangedFromAuthored
		) {
			const restoredBgRef =
				typeof structuredClone === 'function'
					? structuredClone(authoredBgRefSnapshot)
					: (JSON.parse(JSON.stringify(authoredBgRefSnapshot)) as XmlObject);
			cSld['p:bg'] = { 'p:bgRef': restoredBgRef };
			this.reorderCSldBgFirst(cSld, cSld['p:bg'] as XmlObject);
			init.slideNode['p:cSld'] = cSld;
			return;
		}

		// A slide-authored solid/pattern-fill `<p:bgPr>` (no `a:blipFill`) that
		// has not changed on colour, gradient, or image since load: restore the
		// snapshot of it captured at load rather than rebuilding `<a:solidFill>`
		// from `slide.backgroundColor` alone. The flat model has nowhere to
		// carry `a:alpha`, scheme-colour references, or pattern fills, so
		// rebuilding on every untouched save silently dropped them (issue #288:
		// a semi-transparent background lost its `a:alpha` the moment the deck
		// round-tripped, even when nobody touched the background).
		//
		// Deliberately a SNAPSHOT (authoredBackground.rawBgPr), not the live
		// existingBgPr read above: this.slideMap caches and reuses the same
		// parsed slide XML object across every save in a handler session, and
		// applyBackground mutates p:cSld in place, so a second save (e.g. after
		// an edit was reverted) would otherwise see the FIRST save's output as
		// 'existing', not what the file actually authored.
		//
		// Only a slide the loader actually parsed carries a record to compare
		// against; an SDK-built slide with no record is never treated as
		// 'unchanged', so a caller placing a fresh <p:bg> on a slide it built
		// from scratch still goes through the normal build/embed path below.
		const authoredBgPrSnapshot = init.authoredBackground?.rawBgPr;
		if (
			authoredBgPrSnapshot !== undefined &&
			authoredBgPrSnapshot['a:blipFill'] === undefined &&
			!hasDataUrlBackgroundImage &&
			backgroundImageUnchangedFromAuthored &&
			backgroundColorUnchangedFromAuthored &&
			backgroundGradientUnchangedFromAuthored
		) {
			const restoredBgPr =
				typeof structuredClone === 'function'
					? structuredClone(authoredBgPrSnapshot)
					: (JSON.parse(JSON.stringify(authoredBgPrSnapshot)) as XmlObject);
			// Assign BEFORE reordering: reorderCSldBgFirst's fast path assumes
			// cSld['p:bg'] already holds the value the caller wants and only
			// fixes key order, so it no-ops (dropping the restored value) when
			// p:bg happens to already be the first key, which it always is
			// after any prior regenerate on this same cached slide XML object.
			cSld['p:bg'] = { 'p:bgPr': restoredBgPr };
			this.reorderCSldBgFirst(cSld, cSld['p:bg'] as XmlObject);
			init.slideNode['p:cSld'] = cSld;
			return;
		}

		const backgroundProperties: XmlObject = {};
		// Embed ANY resolvable background image (data URL, or a fetched
		// blob:/http(s):///pptx-resource:// URL), not just data URLs. A freshly
		// applied background (e.g. from a design/theme preview) is typically a
		// bundled or remote URL; embedding it here is what makes it appear in
		// PowerPoint after save instead of being dropped.
		if (hasBackgroundImage) {
			const parsedBackgroundImage = await init.resolveImageToBytes(rawBackgroundImage);
			if (parsedBackgroundImage) {
				const backgroundImagePath = init.saveState.mediaPathForContent(
					parsedBackgroundImage.bytes,
					parsedBackgroundImage.extension,
				);
				const backgroundRelationshipId = init.relationshipRegistry.relationshipIdFor(
					init.slideImageRelationshipType,
					backgroundImagePath.replace(/^ppt\//, '../'),
				);
				backgroundProperties['a:blipFill'] = reorderObjectKeys(
					{
						...(foreignPicture ? existingBlipFill : { 'a:stretch': { 'a:fillRect': {} } }),
						'a:blip': { '@_r:embed': backgroundRelationshipId },
					},
					BLIP_FILL_ORDER,
				);
			} else {
				init.reportUnsupportedBackground?.(rawBackgroundImage);
			}
		}
		// A gradient comes next, the precedence the renderers paint with
		// (picture over gradient over colour). Only a structured gradient can
		// be written; the CSS string alone is not a DrawingML gradient.
		if (backgroundProperties['a:blipFill'] === undefined && hasBackgroundGradient) {
			const gradFill = init.buildBackgroundGradientFill?.();
			if (gradFill) {
				backgroundProperties['a:gradFill'] = gradFill;
			} else if (!hasBackgroundColor && !hasBackgroundImage) {
				// A gradient-only background would otherwise vanish without a word.
				init.reportUnsupportedGradient?.();
			}
		}
		// Fall back to a solid colour only when no image or gradient was written.
		if (
			backgroundProperties['a:blipFill'] === undefined &&
			backgroundProperties['a:gradFill'] === undefined &&
			hasBackgroundColor &&
			init.slide.backgroundColor
		) {
			backgroundProperties['a:solidFill'] = {
				'a:srgbClr': {
					'@_val': init.slide.backgroundColor.replace('#', '').toUpperCase(),
				},
			};
		}

		// Guarantee a schema-valid <p:bgPr>: only emit <a:effectLst/> when a
		// fill child precedes it. EG_FillProperties is required before
		// a:effectLst in CT_BackgroundProperties.
		const hasFillChild =
			backgroundProperties['a:blipFill'] !== undefined ||
			backgroundProperties['a:solidFill'] !== undefined ||
			backgroundProperties['a:gradFill'] !== undefined ||
			backgroundProperties['a:pattFill'] !== undefined ||
			backgroundProperties['a:noFill'] !== undefined ||
			backgroundProperties['a:grpFill'] !== undefined;
		if (hasFillChild) {
			backgroundProperties['a:effectLst'] = {};
		}

		// Round-trip <p:bgPr/@shadeToTitle> when the slide carries the flag.
		// ECMA-376 §19.3.1.2 (CT_BackgroundProperties).
		if (init.slide.backgroundShadeToTitle === true) {
			backgroundProperties['@_shadeToTitle'] = '1';
		} else if (init.slide.backgroundShadeToTitle === false) {
			backgroundProperties['@_shadeToTitle'] = '0';
		}

		if (!hasFillChild) {
			// No fill child could be produced (e.g. a background image whose URL
			// could not be resolved to bytes). Prefer preserving any existing
			// <p:bg> over dropping it, so an unresolvable image does not silently
			// wipe a background that was there. Only when there is nothing to
			// preserve do we remove <p:bg> (avoids emitting invalid XML).
			if (existingBg !== undefined) {
				this.reorderCSldBgFirst(cSld, existingBg);
				init.slideNode['p:cSld'] = cSld;
				return;
			}
			delete cSld['p:bg'];
			init.slideNode['p:cSld'] = cSld;
			return;
		}

		// OOXML CT_CommonSlideData requires child order: bg, spTree,
		// custDataLst, controls, extLst. Rebuild p:cSld with p:bg first
		// so fast-xml-parser emits it before any other children.
		const rebuiltCSld: XmlObject = { 'p:bg': { 'p:bgPr': backgroundProperties } };
		for (const key of Object.keys(cSld)) {
			if (key === 'p:bg') {
				continue;
			}
			rebuiltCSld[key] = cSld[key];
		}
		init.slideNode['p:cSld'] = rebuiltCSld;
	}

	private reorderCSldBgFirst(cSld: XmlObject, bg: XmlObject): void {
		const keys = Object.keys(cSld);
		if (keys.length > 0 && keys[0] === 'p:bg') {
			// Already first; nothing to do.
			return;
		}
		const reordered: XmlObject = { 'p:bg': bg };
		for (const key of keys) {
			if (key === 'p:bg') {
				continue;
			}
			reordered[key] = cSld[key];
		}
		for (const key of Object.keys(cSld)) {
			delete cSld[key];
		}
		for (const key of Object.keys(reordered)) {
			cSld[key] = reordered[key];
		}
	}
}
