import { blendColorOntoWhite } from '../../../../color/color-primitives';
import type { PptxImageProperties, PptxSlideBackgroundPattern, XmlObject } from '../../types';
import { partRelsPath } from '../../utils/part-rels-path';
import { stripParentDirSegments } from '../../utils/strip-parent-dir-segments';
import { xmlAttr, xmlAttrNumber, xmlChild, xmlPath } from '../../utils/xml-access';
import { visitMarkupRelationships } from './element-relationship-ids';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeThemeBackgroundPicture';

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/**
	 * Preserve the visual properties authored on a background `a:blipFill`.
	 *
	 * The decoded image URL alone is not enough to reproduce PowerPoint: crop,
	 * stretch/tile placement and blip effects such as `a:alphaModFix` live next
	 * to the relationship id and otherwise disappear during slide assembly.
	 */
	protected extractBackgroundImageProperties(
		slideXml: XmlObject,
		rootElement: string = 'p:sld',
	): PptxImageProperties | undefined {
		try {
			const blipFill = xmlPath(slideXml, rootElement, 'p:cSld', 'p:bg', 'p:bgPr', 'a:blipFill');
			if (blipFill) {
				return this.withoutBakedColorEffects(blipFill, this.readBlipFillImageProperties(blipFill));
			}
			return this.themeBackgroundPictureProperties(slideXml, rootElement);
		} catch (error) {
			console.warn('Failed to extract background image properties:', error);
			return undefined;
		}
	}

	protected async extractBackgroundImage(
		slideXml: XmlObject,
		slidePath: string,
		rootElement: string = 'p:sld',
	): Promise<string | undefined> {
		try {
			const blipFill = xmlPath(slideXml, rootElement, 'p:cSld', 'p:bg', 'p:bgPr', 'a:blipFill');
			const rEmbed = xmlAttr(xmlChild(blipFill, 'a:blip'), 'r:embed');
			if (!blipFill || !rEmbed) {
				// A `p:bgRef` into the theme can select a picture fill.
				return await this.loadThemeBackgroundPicture(slideXml, rootElement);
			}

			const slideRels = this.slideRelsMap.get(slidePath);
			const target = slideRels?.get(rEmbed);
			if (!target) {
				return undefined;
			}

			// Load H3: external URL gating. Refuse to pass through
			// http(s):// background images unless allowExternalImages
			// is explicitly enabled.
			if (target.startsWith('http://') || target.startsWith('https://')) {
				if (this.allowExternalImages !== true) {
					return undefined;
				}
				return target;
			}
			// Recoloured by its colour effects, so every renderer paints what PowerPoint does.
			return await this.loadOwnBackgroundPicture(
				blipFill,
				this.resolveImagePath(slidePath, target),
			);
		} catch (e) {
			console.warn('Failed to extract background image:', e);
		}
		return undefined;
	}

	protected extractBackgroundColor(
		slideXml: XmlObject,
		rootElement: string = 'p:sld',
	): string | undefined {
		try {
			const bg = xmlPath(slideXml, rootElement, 'p:cSld', 'p:bg');
			if (!bg) {
				return undefined;
			}

			// Try solid fill from bgPr
			const bgPr = xmlChild(bg, 'p:bgPr');
			if (bgPr) {
				const solidFill = xmlChild(bgPr, 'a:solidFill');
				if (solidFill) {
					return this.blendBackgroundColorOntoWhite(
						this.parseColor(solidFill),
						this.extractColorOpacity(solidFill),
					);
				}
				// Pattern fill foreground colour as fallback for solid rendering
				const pattFill = xmlChild(bgPr, 'a:pattFill');
				if (pattFill) {
					const fgClrNode = xmlChild(pattFill, 'a:fgClr');
					const fgClr = this.blendBackgroundColorOntoWhite(
						this.parseColor(fgClrNode),
						this.extractColorOpacity(fgClrNode),
					);
					if (fgClr) {
						return fgClr;
					}
					const bgClrNode = xmlChild(pattFill, 'a:bgClr');
					const bgClr = this.blendBackgroundColorOntoWhite(
						this.parseColor(bgClrNode),
						this.extractColorOpacity(bgClrNode),
					);
					if (bgClr) {
						return bgClr;
					}
				}
			}

			// Try bgRef (reference to theme background fill style list)
			const bgRef = xmlChild(bg, 'p:bgRef');
			if (bgRef) {
				return this.resolveBackgroundRefColor(bgRef);
			}
		} catch {
			// Ignore background parsing errors
		}
		return undefined;
	}

	/**
	 * The colour a slide master or layout paints from its own `p:bg`, resolved exactly as a
	 * slide's background is: through the active master's colour map and format scheme, with
	 * `clrMapOverride` (a layout's `p:clrMapOvr`, or `null`) taking precedence. The caller makes
	 * the part's master active first; a master's `bgRef` on `bg1` means `dk1` under a dark
	 * `p:clrMap`, which no other state can tell.
	 */
	protected extractTemplateBackgroundColor(
		partXml: XmlObject | undefined,
		rootTag: 'p:sldMaster' | 'p:sldLayout',
		clrMapOverride: Record<string, string> | null,
	): string | undefined {
		if (!partXml) {
			return undefined;
		}
		const previousOverride = this.currentSlideClrMapOverride;
		this.currentSlideClrMapOverride = clrMapOverride;
		try {
			return this.extractBackgroundColor(partXml, rootTag);
		} finally {
			this.currentSlideClrMapOverride = previousOverride;
		}
	}

	/**
	 * Composite a resolved background colour with its `a:alpha` (or
	 * `a:alphaMod`/`a:alphaOff`) opacity onto opaque white.
	 *
	 * PowerPoint renders a semi-transparent slide/layout/master background
	 * against white, never against whatever happens to sit behind the
	 * viewer's stage (a white canvas, a dark presentation-mode backdrop, a
	 * thumbnail strip). Blending once here keeps `backgroundColor` a plain
	 * `#RRGGBB` value that looks the same on every backdrop, matching
	 * PowerPoint rather than emitting `rgba()` and letting alpha bleed
	 * through whatever the stage happens to be. See issue #288.
	 */
	private blendBackgroundColorOntoWhite(
		color: string | undefined,
		opacity: number | undefined,
	): string | undefined {
		return color ? blendColorOntoWhite(color, opacity) : color;
	}

	/**
	 * A deep-cloned snapshot of the slide's own `<p:bgPr>`, exactly as parsed,
	 * for the save writer to restore verbatim when nothing about the
	 * background changed (see {@link AuthoredSlideBackground.rawBgPr}).
	 *
	 * Deep-cloned rather than returned by reference: `extractBackgroundColor`
	 * flattens this same node into a single colour string that survives on
	 * the model across an arbitrary number of saves in one handler session,
	 * while `slideXml` here is the cached parse of the ORIGINAL part, which
	 * later saves mutate in place. A live reference would go stale the moment
	 * a save touched the slide for an unrelated reason.
	 */
	/**
	 * Whether the part has its own `<p:bg>`. The nearest part with one owns the whole background:
	 * a layout's solid fill hides the master's picture or gradient, and a slide's hides both.
	 */
	protected hasOwnBackground(partXml: XmlObject, rootElement: string = 'p:sld'): boolean {
		return xmlPath(partXml, rootElement, 'p:cSld', 'p:bg') !== undefined;
	}

	protected extractOwnBackgroundNode(
		slideXml: XmlObject,
		rootElement: string = 'p:sld',
	): XmlObject | undefined {
		try {
			const bgPr = xmlPath(slideXml, rootElement, 'p:cSld', 'p:bg', 'p:bgPr');
			if (!bgPr) {
				return undefined;
			}
			if (typeof structuredClone === 'function') {
				return structuredClone(bgPr);
			}
			return JSON.parse(JSON.stringify(bgPr)) as XmlObject;
		} catch {
			return undefined;
		}
	}

	/** The targets of the pictures that the picture fill in `props`, read from a slide, names. */
	protected backgroundPictureTargets(
		slidePath: string,
		props: XmlObject,
	): ReadonlyMap<string, string> | undefined {
		if (!props['a:blipFill']) return undefined;
		const targets = new Map<string, string>();
		const relationships = this.slideRelsMap.get(slidePath);
		visitMarkupRelationships(props, (node, key) => {
			const id = node[key] as string;
			const target = relationships?.get(id);
			if (target) targets.set(id, target);
		});
		return targets;
	}

	/**
	 * The `<p:bgRef>` twin of {@link extractOwnBackgroundNode}: a deep-cloned
	 * snapshot of the slide's own `<p:bgRef idx="…"><a:schemeClr .../></p:bgRef>`
	 * (a background that follows the theme's `a:bgFillStyleLst` rather than
	 * carrying a literal fill), for the save writer to restore verbatim.
	 *
	 * Without this, a slide authoring `p:bgRef` had no snapshot at all (only
	 * `p:bgPr` was captured), so the save writer's "nothing changed, preserve
	 * verbatim" guard never matched and it fell through to rebuilding
	 * `<p:bgPr><a:solidFill><a:srgbClr .../></a:solidFill></p:bgPr>` from the
	 * flattened colour on every save, replacing the theme reference with a
	 * literal fill and severing the slide from later theme changes.
	 */
	protected extractOwnBackgroundRefNode(
		slideXml: XmlObject,
		rootElement: string = 'p:sld',
	): XmlObject | undefined {
		try {
			const bgRef = xmlPath(slideXml, rootElement, 'p:cSld', 'p:bg', 'p:bgRef');
			if (!bgRef) {
				return undefined;
			}
			if (typeof structuredClone === 'function') {
				return structuredClone(bgRef);
			}
			return JSON.parse(JSON.stringify(bgRef)) as XmlObject;
		} catch {
			return undefined;
		}
	}

	/**
	 * Resolve a `<p:bgRef>` element to a flat colour string.
	 *
	 * Per ECMA-376 §20.1.4.2.10 the `@idx` attribute selects an entry
	 * from one of two style matrices on the active theme:
	 *
	 * - `idx == 0` → no fill (transparent / undefined)
	 * - `1 ≤ idx ≤ 999` → `fmtScheme/fillStyleLst[idx-1]`
	 * - `1001 ≤ idx ≤ 1003` → `fmtScheme/bgFillStyleLst[idx-1001]`
	 *
	 * When the resolved fill is a gradient or pattern we surface its
	 * primary colour; gradient CSS is handled separately by
	 * {@link extractBackgroundGradient}. The colour child of `bgRef`
	 * acts as the `phClr` placeholder for any `phClr` tokens inside the
	 * referenced fill definition.
	 */
	protected resolveBackgroundRefColor(bgRef: XmlObject): string | undefined {
		const idx = xmlAttrNumber(bgRef, 'idx') ?? 0;

		// idx == 0 → no fill
		if (idx === 0) {
			return undefined;
		}

		// Direct solid fill child overrides any matrix lookup
		const solidFill = xmlChild(bgRef, 'a:solidFill');
		if (solidFill) {
			return this.blendBackgroundColorOntoWhite(
				this.parseColor(solidFill),
				this.extractColorOpacity(solidFill),
			);
		}

		// The colour choice on bgRef itself acts as the phClr supplier.
		const overrideColor = this.blendBackgroundColorOntoWhite(
			this.parseColor(bgRef),
			this.extractColorOpacity(bgRef),
		);

		if (this.themeFormatScheme) {
			let fillDef = undefined as (typeof this.themeFormatScheme)['fillStyles'][number] | undefined;
			if (idx >= 1 && idx <= 999) {
				fillDef = this.themeFormatScheme.fillStyles[idx - 1];
			} else if (idx >= 1001 && idx <= 1003) {
				fillDef = this.themeFormatScheme.backgroundFillStyles[idx - 1001];
			}

			if (fillDef) {
				const fillColor = this.blendBackgroundColorOntoWhite(fillDef.color, fillDef.opacity);
				switch (fillDef.kind) {
					case 'none':
						return undefined;
					case 'solid':
						return overrideColor || fillColor;
					case 'gradient':
						return overrideColor || fillColor;
					case 'pattern':
						return overrideColor || fillColor || fillDef.patternBackgroundColor;
				}
			}
		}

		if (overrideColor) {
			return overrideColor;
		}

		// Out-of-range or missing scheme — log & fall through to white so the
		// renderer doesn't blank the slide.
		if (idx !== 0) {
			console.warn(
				`bgRef @idx=${idx} did not resolve to a fill style (theme has ${
					this.themeFormatScheme?.fillStyles.length ?? 0
				} fillStyleLst / ${
					this.themeFormatScheme?.backgroundFillStyles.length ?? 0
				} bgFillStyleLst entries); falling back to #FFFFFF.`,
			);
		}
		return '#FFFFFF';
	}

	/**
	 * Extract a structured pattern fill (`<a:pattFill>`) from a slide
	 * background. Returns the preset name plus resolved fg/bg colours so
	 * renderers can draw a real SVG pattern instead of a flat fill.
	 *
	 * `a:alpha` (or `a:alphaMod`/`a:alphaOff`) on either `a:fgClr` or
	 * `a:bgClr` is composited onto white the same way the flat-colour
	 * fallback in {@link extractBackgroundColor} already does, matching how
	 * PowerPoint renders a semi-transparent pattern colour: always against
	 * white, never against whatever backdrop happens to sit behind the
	 * stage. See issue #288.
	 *
	 * ECMA-376 §20.1.8.47.
	 */
	protected extractBackgroundPattern(
		slideXml: XmlObject,
		rootElement: string = 'p:sld',
	): PptxSlideBackgroundPattern | undefined {
		try {
			const pattFill = xmlPath(slideXml, rootElement, 'p:cSld', 'p:bg', 'p:bgPr', 'a:pattFill');
			if (!pattFill) {
				return undefined;
			}
			const preset = (xmlAttr(pattFill, 'prst') ?? '').trim();
			if (!preset) {
				return undefined;
			}
			const fgClrNode = xmlChild(pattFill, 'a:fgClr');
			const bgClrNode = xmlChild(pattFill, 'a:bgClr');
			const fgColor = this.blendBackgroundColorOntoWhite(
				this.parseColor(fgClrNode),
				this.extractColorOpacity(fgClrNode),
			);
			const bgColor = this.blendBackgroundColorOntoWhite(
				this.parseColor(bgClrNode),
				this.extractColorOpacity(bgClrNode),
			);
			return {
				preset,
				fgColor,
				bgColor,
			};
		} catch {
			return undefined;
		}
	}

	/**
	 * Extract the `<p:bgPr/@shadeToTitle>` boolean attribute from a slide
	 * background. Captured here purely as a passthrough flag on the model;
	 * the actual "shade the gradient toward the title colour" effect is
	 * applied downstream by `pptx-viewer-shared`'s `getSlideBackgroundStyle`
	 * (`render/background-shade-to-title.ts`), not by core.
	 *
	 * ECMA-376 §19.3.1.2 (CT_BackgroundProperties).
	 */
	protected extractBackgroundShadeToTitle(
		slideXml: XmlObject,
		rootElement: string = 'p:sld',
	): boolean | undefined {
		try {
			const bgPr = xmlPath(slideXml, rootElement, 'p:cSld', 'p:bg', 'p:bgPr');
			if (!bgPr) {
				return undefined;
			}
			const raw = xmlAttr(bgPr, 'shadeToTitle');
			if (raw === undefined) {
				return undefined;
			}
			const normalized = raw.trim().toLowerCase();
			return normalized === '1' || normalized === 'true';
		} catch {
			return undefined;
		}
	}

	/**
	 * Extract a CSS gradient string from a slide/layout/master background.
	 * Handles `a:gradFill` within `p:bgPr` and gradient-based `p:bgRef`.
	 */
	protected extractBackgroundGradient(
		slideXml: XmlObject,
		rootElement: string = 'p:sld',
	): string | undefined {
		try {
			const bg = xmlPath(slideXml, rootElement, 'p:cSld', 'p:bg');
			if (!bg) {
				return undefined;
			}

			const gradFill = xmlPath(bg, 'p:bgPr', 'a:gradFill');
			if (gradFill) {
				return this.extractGradientFillCss(gradFill);
			}

			// bgRef may reference a theme background fill that is a gradient
			const bgRef = xmlChild(bg, 'p:bgRef');
			if (bgRef && this.themeFormatScheme) {
				const idx = xmlAttrNumber(bgRef, 'idx') ?? 0;
				if (idx >= 1001) {
					const offset = idx - 1001;
					const fillDef = this.themeFormatScheme.backgroundFillStyles[offset];
					if (fillDef?.kind === 'gradient' && fillDef.rawNode) {
						const overrideColor = this.parseColor(bgRef);
						if (overrideColor) {
							const result = this.reResolveGradientWithPhClr(
								fillDef.rawNode as XmlObject,
								overrideColor,
							);
							return result.css;
						}
						return fillDef.gradientCss;
					}
				}
			}
		} catch {
			// Ignore
		}
		return undefined;
	}

	/**
	 * Reuse the cached parse of a layout XML part, parsing (and caching) on a
	 * miss. Background resolution runs per slide but the layout/master parts are
	 * large (a themed master can be ~200 KB); re-parsing them for every slide
	 * dominated load time, so share the same parsed object `getLayoutElements`
	 * already populated.
	 */
	protected async resolveCachedLayoutXml(layoutPath: string): Promise<XmlObject | undefined> {
		const cached = this.layoutXmlMap.get(layoutPath);
		if (cached) {
			return cached;
		}
		const xml = await this.readPartText(layoutPath);
		if (!xml) {
			return undefined;
		}
		const parsed = this.parser.parse(xml) as XmlObject;
		this.layoutXmlMap.set(layoutPath, parsed);
		return parsed;
	}

	/** Reuse the cached parse of a master XML part, parsing (and caching) on a miss. */
	protected async resolveCachedMasterXml(masterPath: string): Promise<XmlObject | undefined> {
		const cached = this.masterXmlMap.get(masterPath);
		if (cached) {
			return cached;
		}
		const xml = await this.readPartText(masterPath);
		if (!xml) {
			return undefined;
		}
		const parsed = this.parser.parse(xml) as XmlObject;
		this.masterXmlMap.set(masterPath, parsed);
		return parsed;
	}

	protected async getMasterBackgroundImage(layoutPath: string): Promise<string | undefined> {
		const layoutRels = this.slideRelsMap.get(layoutPath);
		if (!layoutRels) {
			return undefined;
		}

		for (const [, target] of layoutRels.entries()) {
			if (target.includes('slideMaster')) {
				const layoutDir = layoutPath.substring(0, layoutPath.lastIndexOf('/') + 1);
				const masterPath = target.startsWith('/')
					? target.substring(1)
					: target.startsWith('..')
						? this.resolvePath(layoutDir, target)
						: `ppt/${stripParentDirSegments(target)}`;

				try {
					const masterXmlObj = await this.resolveCachedMasterXml(masterPath);
					if (masterXmlObj) {
						const masterRelsPath = partRelsPath(masterPath);
						await this.loadSlideRelationships(masterPath, masterRelsPath);

						return this.extractBackgroundImage(masterXmlObj, masterPath, 'p:sldMaster');
					}
				} catch {
					// Ignore
				}
				break;
			}
		}
		return undefined;
	}

	protected async getMasterBackgroundImageProperties(
		layoutPath: string,
	): Promise<PptxImageProperties | undefined> {
		const layoutRels = this.slideRelsMap.get(layoutPath);
		if (!layoutRels) {
			return undefined;
		}

		for (const [, target] of layoutRels.entries()) {
			if (!target.includes('slideMaster')) {
				continue;
			}
			const layoutDir = layoutPath.substring(0, layoutPath.lastIndexOf('/') + 1);
			const masterPath = target.startsWith('/')
				? target.substring(1)
				: target.startsWith('..')
					? this.resolvePath(layoutDir, target)
					: `ppt/${stripParentDirSegments(target)}`;
			try {
				const masterXmlObj = await this.resolveCachedMasterXml(masterPath);
				if (!masterXmlObj) {
					return undefined;
				}
				// The properties depend on whether the picture's colour effects were baked into it.
				if (!this.slideRelsMap.has(masterPath)) {
					await this.loadSlideRelationships(masterPath, partRelsPath(masterPath));
				}
				await this.extractBackgroundImage(masterXmlObj, masterPath, 'p:sldMaster');
				return this.extractBackgroundImageProperties(masterXmlObj, 'p:sldMaster');
			} catch {
				return undefined;
			}
		}
		return undefined;
	}

	protected async getLayoutBackgroundImage(slidePath: string): Promise<string | undefined> {
		const slideRels = this.slideRelsMap.get(slidePath);
		if (!slideRels) {
			return undefined;
		}

		for (const [, target] of slideRels.entries()) {
			if (target.includes('slideLayout')) {
				const slideDir = slidePath.substring(0, slidePath.lastIndexOf('/') + 1);
				const layoutPath = target.startsWith('/')
					? target.substring(1)
					: target.startsWith('..')
						? this.resolvePath(slideDir, target)
						: `ppt/${stripParentDirSegments(target)}`;

				try {
					const layoutXmlObj = await this.resolveCachedLayoutXml(layoutPath);
					if (layoutXmlObj) {
						// We need to load layout rels to resolve images
						const layoutRelsPath = partRelsPath(layoutPath);
						await this.loadSlideRelationships(layoutPath, layoutRelsPath);

						const bg = await this.extractBackgroundImage(layoutXmlObj, layoutPath, 'p:sldLayout');

						if (bg || this.hasOwnBackground(layoutXmlObj, 'p:sldLayout')) {
							return bg;
						}

						// Fallback to Master
						return this.getMasterBackgroundImage(layoutPath);
					}
				} catch {
					// Ignore
				}
				break;
			}
		}
		return undefined;
	}

	protected async getLayoutBackgroundImageProperties(
		slidePath: string,
	): Promise<PptxImageProperties | undefined> {
		const slideRels = this.slideRelsMap.get(slidePath);
		if (!slideRels) {
			return undefined;
		}

		for (const [, target] of slideRels.entries()) {
			if (!target.includes('slideLayout')) {
				continue;
			}
			const slideDir = slidePath.substring(0, slidePath.lastIndexOf('/') + 1);
			const layoutPath = target.startsWith('/')
				? target.substring(1)
				: target.startsWith('..')
					? this.resolvePath(slideDir, target)
					: `ppt/${stripParentDirSegments(target)}`;
			try {
				const layoutXmlObj = await this.resolveCachedLayoutXml(layoutPath);
				if (!layoutXmlObj) {
					return undefined;
				}
				const layoutRelsPath = partRelsPath(layoutPath);
				await this.loadSlideRelationships(layoutPath, layoutRelsPath);
				const layoutImage = await this.extractBackgroundImage(
					layoutXmlObj,
					layoutPath,
					'p:sldLayout',
				);
				if (layoutImage) {
					return this.extractBackgroundImageProperties(layoutXmlObj, 'p:sldLayout');
				}
				return this.hasOwnBackground(layoutXmlObj, 'p:sldLayout')
					? undefined
					: this.getMasterBackgroundImageProperties(layoutPath);
			} catch {
				return undefined;
			}
		}
		return undefined;
	}

	protected async getLayoutBackgroundColor(slidePath: string): Promise<string | undefined> {
		const slideRels = this.slideRelsMap.get(slidePath);
		if (!slideRels) {
			return undefined;
		}

		for (const [, target] of slideRels.entries()) {
			if (target.includes('slideLayout')) {
				const slideDir = slidePath.substring(0, slidePath.lastIndexOf('/') + 1);
				const layoutPath = target.startsWith('/')
					? target.substring(1)
					: target.startsWith('..')
						? this.resolvePath(slideDir, target)
						: `ppt/${stripParentDirSegments(target)}`;

				try {
					const layoutXmlObj = await this.resolveCachedLayoutXml(layoutPath);
					if (layoutXmlObj) {
						const layoutBg = this.extractBackgroundColor(layoutXmlObj, 'p:sldLayout');
						if (layoutBg) {
							return layoutBg;
						}

						// Fallback to master background colour
						return this.getMasterBackgroundColor(layoutPath);
					}
				} catch {
					// Ignore
				}
				break;
			}
		}
		return undefined;
	}

	/**
	 * Resolve the slide master's background colour given a layout path.
	 */
	protected async getMasterBackgroundColor(layoutPath: string): Promise<string | undefined> {
		const layoutRels = this.slideRelsMap.get(layoutPath);
		if (!layoutRels) {
			return undefined;
		}

		for (const [, target] of layoutRels.entries()) {
			if (target.includes('slideMaster')) {
				const layoutDir = layoutPath.substring(0, layoutPath.lastIndexOf('/') + 1);
				const masterPath = target.startsWith('/')
					? target.substring(1)
					: target.startsWith('..')
						? this.resolvePath(layoutDir, target)
						: `ppt/${stripParentDirSegments(target)}`;

				try {
					const masterXmlObj = await this.resolveCachedMasterXml(masterPath);
					if (masterXmlObj) {
						return this.extractBackgroundColor(masterXmlObj, 'p:sldMaster');
					}
				} catch {
					// Ignore
				}
				break;
			}
		}
		return undefined;
	}
}
