import type { XmlObject, ZoomPptxElement } from '../../types';
import { generateFontGuid } from '../../utils/font-deobfuscation';
import { ensureXmlChildOrCreate } from '../../utils/xml-access';
import type { SaveSlideContext } from './PptxHandlerRuntimeSaveElementEmbedding';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveOleEmbedding';
import { buildZoomFrame, ZOOM_FRAME_TAGS } from './zoom-graphic-frame';

const POWERPOINT_2016_NAMESPACE = 'http://schemas.microsoft.com/office/powerpoint/2016/6/main';
const MC_NAMESPACE = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	protected readonly newZoomFallbackByXml = new WeakMap<XmlObject, XmlObject>();
	private readonly generatedZoomEnvelopes = new WeakSet<XmlObject>();

	/** Update an existing slide Zoom or build a new Office 2016 Zoom node. */
	protected createOrUpdateSlideZoomXml(
		el: ZoomPptxElement,
		shape: XmlObject | undefined,
		ctx: SaveSlideContext,
	): XmlObject | undefined {
		if (el.zoomType !== 'slide') {
			return shape;
		}
		const targetSlideId = this.numericSlideIdAt(el.targetSlideIndex);
		if (!targetSlideId) {
			return undefined;
		}
		const relationshipId = this.ensureZoomPreviewRelationship(el, shape, ctx);
		if (!shape) {
			this.ensureZoomShapeId(el, ctx);
			shape = this.buildSlideZoomXml(el, targetSlideId, relationshipId);
			this.newZoomFallbackByXml.set(shape, this.buildZoomFallbackPicture(el, relationshipId));
			return shape;
		}

		const zoomObject = shape['pslz:sldZmObj'] as XmlObject | undefined;
		const zoomProperties = zoomObject?.['pslz:zmPr'] as XmlObject | undefined;
		const shapeProperties = zoomProperties?.['p166:spPr'] as XmlObject | undefined;
		if (!zoomObject || !zoomProperties || !shapeProperties) {
			return undefined;
		}
		zoomObject['@_sldId'] = targetSlideId;
		this.applyZoomPlayback(zoomProperties, el);
		this.applyZoomTransform(shapeProperties, el);
		this.applyZoomBlipRelationship(zoomProperties, relationshipId);
		this.updateZoomFallback(shape, el, relationshipId);
		return shape;
	}

	/** Wrap SDK-created Zoom nodes in their required Choice/Fallback envelope. */
	protected wrapNewZoomEnvelopes(spTree: XmlObject, zooms: readonly XmlObject[]): void {
		const existing = this.ensureArray(spTree['mc:AlternateContent']) as XmlObject[];
		const envelopes = existing.filter((envelope) => !this.generatedZoomEnvelopes.has(envelope));
		const wrappedZooms = new Set<XmlObject>();
		for (const zoom of zooms) {
			const fallback = this.newZoomFallbackByXml.get(zoom);
			if (!fallback || this.alternateContentBlockByRawXml.has(zoom)) {
				continue;
			}
			const summaryZoom = zoom['psuz:summaryZmObj'] !== undefined;
			const sectionZoom = !summaryZoom && Boolean(zoom['psezm:sectionZmObj']);
			const prefix = summaryZoom ? 'psuz' : sectionZoom ? 'psezm' : 'pslz';
			const tag = summaryZoom ? 'psuz:summaryZm' : sectionZoom ? 'psezm:sectionZm' : 'pslz:sldZm';
			const choice: XmlObject = {
				'@_Requires': prefix,
				'@_xmlns:p166': POWERPOINT_2016_NAMESPACE,
			};
			choice[`@_xmlns:${prefix}`] = ZOOM_FRAME_TAGS[tag];
			choice['p:graphicFrame'] = buildZoomFrame(tag, zoom, fallback);
			const fallbackBranch: XmlObject = {};
			fallbackBranch[summaryZoom ? 'p:grpSp' : 'p:pic'] = fallback;
			const envelope: XmlObject = {
				'@_xmlns:mc': MC_NAMESPACE,
				'mc:Choice': choice,
				'mc:Fallback': fallbackBranch,
			};
			this.generatedZoomEnvelopes.add(envelope);
			envelopes.push(envelope);
			wrappedZooms.add(zoom);
		}
		for (const tag of Object.keys(ZOOM_FRAME_TAGS)) {
			const nodes = this.ensureArray(spTree[tag]) as XmlObject[];
			const remaining = nodes.filter((node) => !wrappedZooms.has(node));
			if (remaining.length > 0) spTree[tag] = remaining;
			else delete spTree[tag];
		}
		if (envelopes.length > 0) spTree['mc:AlternateContent'] = envelopes;
		else delete spTree['mc:AlternateContent'];
	}

	private numericSlideIdAt(index: number): string | undefined {
		const presentation = this.presentationData?.['p:presentation'] as XmlObject | undefined;
		const list = presentation?.['p:sldIdLst'] as XmlObject | undefined;
		const entries = this.ensureArray(list?.['p:sldId']) as XmlObject[];
		const value = entries[index]?.['@_id'];
		return value === undefined ? undefined : String(value);
	}

	protected ensureZoomShapeId(el: ZoomPptxElement, ctx: SaveSlideContext): void {
		if (el.shapeId !== undefined) {
			return;
		}
		let max = 1;
		for (const element of ctx.slide.elements) {
			if (element !== el && element.shapeId !== undefined) {
				const numericId = Number.parseInt(element.shapeId, 10);
				if (Number.isFinite(numericId)) {
					max = Math.max(max, numericId);
				}
			}
		}
		el.shapeId = String(max + 1);
	}

	protected ensureZoomPreviewRelationship(
		el: ZoomPptxElement,
		shape: XmlObject | undefined,
		ctx: SaveSlideContext,
	): string | undefined {
		const slideZoomObject = shape?.['pslz:sldZmObj'] as XmlObject | undefined;
		const sectionZoomObject = shape?.['psezm:sectionZmObj'] as XmlObject | undefined;
		const zoomProperties = (slideZoomObject?.['pslz:zmPr'] ?? sectionZoomObject?.['psezm:zmPr']) as
			| XmlObject
			| undefined;
		const blip = (zoomProperties?.['p166:blipFill'] as XmlObject | undefined)?.['a:blip'] as
			| XmlObject
			| undefined;
		let relationshipId = String(blip?.['@_r:embed'] ?? '').trim() || undefined;
		let imagePath = el.imagePath;
		if (typeof el.imageData === 'string') {
			const parsed = this.parseDataUrlToBytes(el.imageData);
			if (parsed) {
				const use = ctx.saveSession.media.use(imagePath, ctx.slide.id, el.imageData);
				if (!imagePath || !use) {
					imagePath = ctx.saveSession.nextMediaPath(parsed.extension);
					// A replacement can share its previous relationship or image part with another picture.
					relationshipId = undefined;
				}
				if (use !== 'keep') this.zip.file(imagePath, parsed.bytes);
			}
		}
		if (!imagePath) {
			return relationshipId;
		}
		relationshipId = ctx.slideRelationshipRegistry.ownRelationshipId(
			relationshipId,
			ctx.slideImageRelationshipType,
		);
		ctx.slideRelationshipRegistry.upsertRelationship(
			relationshipId,
			ctx.slideImageRelationshipType,
			imagePath.replace(/^ppt\//u, '../'),
		);
		el.imagePath = imagePath;
		return relationshipId;
	}

	private buildSlideZoomXml(
		el: ZoomPptxElement,
		targetSlideId: string,
		relationshipId: string | undefined,
	): XmlObject {
		const zoomProperties: XmlObject = {
			'@_id': `{${generateFontGuid()}}`,
			'@_imageType': 'preview',
			'p166:blipFill': this.buildZoomBlipFill(relationshipId),
			'p166:spPr': this.buildZoomShapeProperties(el),
		};
		this.applyZoomPlayback(zoomProperties, el);
		return {
			'pslz:sldZmObj': {
				'@_sldId': targetSlideId,
				'pslz:zmPr': zoomProperties,
			},
		};
	}

	protected applyZoomPlayback(
		properties: XmlObject,
		playback: Pick<
			ZoomPptxElement,
			'returnToParent' | 'transitionDurationMs' | 'zoomImageType' | 'zoomShowBackground'
		>,
	): void {
		if (playback.zoomImageType !== undefined) properties['@_imageType'] = playback.zoomImageType;
		if (playback.zoomShowBackground !== undefined)
			properties['@_showBg'] = playback.zoomShowBackground ? '1' : '0';
		if (playback.returnToParent !== undefined) {
			properties['@_returnToParent'] = playback.returnToParent ? '1' : '0';
		}
		if (playback.transitionDurationMs !== undefined) {
			properties['@_transitionDur'] = String(playback.transitionDurationMs);
		}
	}

	protected buildZoomBlipFill(relationshipId: string | undefined): XmlObject {
		return {
			'a:blip': relationshipId ? { '@_r:embed': relationshipId } : {},
			'a:stretch': { 'a:fillRect': {} },
		};
	}

	protected buildZoomShapeProperties(el: ZoomPptxElement): XmlObject {
		const result: XmlObject = {
			'a:xfrm': {},
			'a:prstGeom': { '@_prst': 'rect', 'a:avLst': {} },
		};
		this.applyZoomTransform(result, el);
		return result;
	}

	protected applyZoomTransform(shapeProperties: XmlObject, el: ZoomPptxElement): void {
		const emu = PptxHandlerRuntime.EMU_PER_PX;
		const transform = ensureXmlChildOrCreate(shapeProperties, 'a:xfrm');
		transform['a:off'] = {
			'@_x': String(Math.round(el.x * emu)),
			'@_y': String(Math.round(el.y * emu)),
		};
		transform['a:ext'] = {
			'@_cx': String(Math.round(Math.max(el.width, 1) * emu)),
			'@_cy': String(Math.round(Math.max(el.height, 1) * emu)),
		};
		if (el.rotation !== undefined) {
			transform['@_rot'] = String(Math.round(el.rotation * 60000));
		}
		if (el.flipHorizontal) {
			transform['@_flipH'] = '1';
		} else {
			delete transform['@_flipH'];
		}
		if (el.flipVertical) {
			transform['@_flipV'] = '1';
		} else {
			delete transform['@_flipV'];
		}
	}

	protected applyZoomBlipRelationship(
		zoomProperties: XmlObject,
		relationshipId: string | undefined,
	): void {
		if (!relationshipId) {
			return;
		}
		const blipFill = ensureXmlChildOrCreate(zoomProperties, 'p166:blipFill');
		const blip = ensureXmlChildOrCreate(blipFill, 'a:blip');
		blip['@_r:embed'] = relationshipId;
	}

	protected updateZoomFallback(
		shape: XmlObject,
		el: ZoomPptxElement,
		relationshipId: string | undefined,
	): void {
		const block = this.alternateContentBlockByRawXml.get(shape);
		const fallback = block?.rawAc['mc:Fallback'] as XmlObject | undefined;
		const picture = fallback?.['p:pic'] as XmlObject | undefined;
		if (!picture) {
			return;
		}
		const shapeProperties = ensureXmlChildOrCreate(picture, 'p:spPr');
		this.applyZoomTransform(shapeProperties, el);
		if (relationshipId) {
			const blipFill = ensureXmlChildOrCreate(picture, 'p:blipFill');
			const blip = ensureXmlChildOrCreate(blipFill, 'a:blip');
			blip['@_r:embed'] = relationshipId;
		}
	}

	protected buildZoomFallbackPicture(
		el: ZoomPptxElement,
		relationshipId: string | undefined,
	): XmlObject {
		return {
			'p:nvPicPr': {
				'p:cNvPr': {
					'@_id': String(el.shapeId ?? 2),
					'@_name': el.name || el.id,
					...(el.altText ? { '@_descr': el.altText } : {}),
				},
				'p:cNvPicPr': { 'a:picLocks': { '@_noChangeAspect': '1' } },
				'p:nvPr': {},
			},
			'p:blipFill': this.buildZoomBlipFill(relationshipId),
			'p:spPr': this.buildZoomShapeProperties(el),
		};
	}
}
