import { relativePartTarget } from '../../../../opc/clone-part-graph';
import { resolvePartPath } from '../../../../opc/relationships';
import { applyCustomGeometryGuideOverrides } from '../../geometry/custom-geometry-guide-writeback';
import { buildSaveTimeCustomGeometryXml } from '../../geometry/custom-geometry-live-eval';
import {
	avLstForPreset,
	filterValidShapeAdjustmentEntries,
} from '../../geometry/preset-adjustment-validation';
import { hasShapeProperties } from '../../types';
import type {
	XmlObject,
	PptxElement,
	PptxSlide,
	MediaPptxElement,
	PptxImageLikeElement,
	TablePptxElement,
	SmartArtPptxElement,
	ShapePptxElement,
	ImagePptxElement,
	PicturePptxElement,
	PptxTableCell,
	ShapeStyle,
	TextStyle,
} from '../../types';
import { applyDiagramRelationshipIds } from '../../utils/diagram-relationship-ids';
import {
	applyDrawingMediaReference,
	getMediaReferenceContainer,
	isSafeExternalMediaUrl,
	parseDrawingMediaReference,
} from '../../utils/drawing-media-reference';
import { noteClipPart } from '../../utils/new-picture-parts';
import { isSharedSlide } from '../../utils/shared-model';
import { ensureXmlChild } from '../../utils/xml-access';
import { reorderObjectKeys } from '../../utils/xml-reorder';
import type { PptxSaveState, IPptxSlideRelationshipRegistry } from '../builders';
import {
	isExternalTarget,
	isSameRelationshipType,
} from '../builders/PptxSlideRelationshipRegistry';
import type { GroupChildSpaceOwner } from './group-xfrm-preservation';
import { childByLocalName } from './image-a14-xml';
import { mergeMediaP14Extensions } from './media-p14-extension-write';
import { TRANSPARENT_PNG_DATA_URL } from './picture-svg-blip';
import {
	addSvgBlipExtension,
	embeddedSvgBlip,
	pictureBlipFill as readPictureBlipFill,
	rebindPictureBlip,
} from './picture-source-edit';
import { withSegmentSlideJumpTargets } from './run-slide-jump-targets';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveTextWriter';
import { shouldWritePictureGeometry } from './save-picture-geometry-gate';
import {
	applyExistingPictureLayout,
	applyNewPictureLayout,
	type PictureFillSaveContext,
} from './save-picture-fill';
import { cellPictureWriter } from './table-cell-picture-save';
import { buildRichCellParagraphs, hasTableCellSource } from './table-cell-rich-xml';
import { buildCellTextBody, tableCellSegmentsForSave } from './table-cell-segments-xml';

/** Part type used by the Office 2010 media extension's embedded relationship. */
const P14_MEDIA_RELATIONSHIP_TYPE = 'http://schemas.microsoft.com/office/2007/relationships/media';

/** Context passed to per-element save processing. */
export interface SaveSlideContext {
	readonly connectorShapeIds?: ReadonlyMap<string, string>;
	readonly slide: PptxSlide;
	/** While inherited shapes are written into their layout or master: the slide that shows them. */
	readonly hostSlideId?: string;
	readonly slideRelationships: XmlObject[];
	readonly slideRelationshipRegistry: IPptxSlideRelationshipRegistry;
	readonly resolveHyperlinkRelationshipId: (
		target: string,
		forceExternal?: boolean,
	) => string | undefined;
	readonly getSlideRelationshipMap: () => Map<string, string>;
	/** The `Target`, from this part, of the deck's slide at `index`; slides only (a slide jump). */
	readonly slideTargetAt?: ((index: number) => string | undefined) | undefined;
	readonly resolvedMediaBytes: Map<string, { bytes: Uint8Array; extension: string }>;
	readonly saveSession: PptxSaveState;
	readonly slideImageRelationshipType: string;
	readonly slideMediaRelationshipType: string;
	readonly slideVideoRelationshipType: string;
	readonly slideAudioRelationshipType: string;
	/**
	 * The fill the enclosing group hands down to an `<a:grpFill/>` child, set
	 * only while serialising the children of a group (the group writer derives
	 * it per nesting level). Lets the fill writer re-emit authored `a:grpFill`
	 * instead of the colour the load pass resolved onto the child. Absent for a
	 * top-level element.
	 */
	readonly inheritedGroupFill?: ShapeStyle | undefined;
	/**
	 * The ENCLOSING group itself (the immediate parent whose children are
	 * currently being serialised), which already carries the
	 * `GroupChildSpaceOwner` shape `group-xfrm-preservation.ts` needs (its
	 * captured `a:chOff`/`a:chExt` paired with its OWN immutable
	 * `widthEmu`/`heightEmu`). Set only
	 * while serialising the direct children of a group (recomputed at each
	 * nesting level in `buildGroupShapeXml`, never inherited from an outer
	 * group), so `elementTransformUpdater.applyTransform` can invert this
	 * element's CURRENT relative-to-group geometry back into that space (its
	 * exact original child-space `a:off`/`a:ext` EMU verbatim when unchanged,
	 * otherwise the inverse of the parse-time mapping) instead of
	 * `resolveXfrmEmu`'s ordinary (parent-space) comparison. Absent for a
	 * top-level element, where there is no child space to preserve; also
	 * absent (or with no captured chOff/chExt) for a group with none of its
	 * own, in which case `invertChildIntoGroupSpace` returns `undefined` and
	 * the ordinary comparison applies.
	 */
	readonly preserveGroupChildSpace?: GroupChildSpaceOwner;
}

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/**
	 * The relationship of each fill picture by its data URL. A part has a registry for each save, so
	 * the many cells or shapes with one picture have it decoded and compared only once.
	 */
	private readonly embeddedFills = new WeakMap<object, Map<string, string>>();

	/** Serialize table, chart, and SmartArt data when applicable. */
	protected applyDataSerialization(
		shape: XmlObject,
		el: PptxElement,
		slideId: string,
		ctx?: SaveSlideContext,
	): void {
		if (el.type === 'table' && 'tableData' in el && (el as TablePptxElement).tableData) {
			this.serializeTableDataToXml(
				shape,
				(el as TablePptxElement).tableData!,
				(xmlCell, cell) => this.writeTableCellSegments(xmlCell, cell, ctx, el.id),
				ctx && cellPictureWriter(this.pictureFillSaveContext(el, ctx)),
			);
		}
		if (el.type === 'chart' && 'chartData' in el && el.chartData) {
			this.serializeChartDataToXml(el.chartData, slideId);
		}
		if (el.type === 'smartArt' && 'smartArtData' in el) {
			const saEl = el as SmartArtPptxElement;
			if (saEl.smartArtData?.dataRelId) {
				applyDiagramRelationshipIds(shape, saEl.smartArtData);
				this.serializeSmartArtDataToXml(saEl, slideId);
			}
		}
	}

	/**
	 * Write a cell's `a:txBody` from its rich segments, through the same
	 * paragraph and run writer as shape text. `false` when the cell has none
	 * to write (every loaded cell), so the caller writes its flat text.
	 */
	private writeTableCellSegments(
		xmlCell: XmlObject,
		cell: PptxTableCell,
		links: Pick<SaveSlideContext, 'resolveHyperlinkRelationshipId' | 'slideTargetAt'> | undefined,
		elementId?: string,
	): boolean {
		const segments = tableCellSegmentsForSave(cell);
		if (!segments) {
			return false;
		}
		// An edited cell read from the deck keeps each run's own markup.
		if (hasTableCellSource(segments)) {
			xmlCell['a:txBody'] = buildCellTextBody(
				xmlCell['a:txBody'] as XmlObject | undefined,
				buildRichCellParagraphs(segments, (style) =>
					this.createRunPropertiesFromTextStyle(style, links?.resolveHyperlinkRelationshipId),
				),
			);
			return true;
		}
		const paragraphs = this.createParagraphsFromTextContent(
			cell.text,
			cell.style?.align ? ({ align: cell.style.align } as TextStyle) : undefined,
			withSegmentSlideJumpTargets(segments, links?.slideTargetAt, (index) =>
				this.reportMissingSlideJumpTarget(elementId, index),
			),
			links?.resolveHyperlinkRelationshipId,
		);
		xmlCell['a:txBody'] = buildCellTextBody(
			xmlCell['a:txBody'] as XmlObject | undefined,
			paragraphs,
		);
		return true;
	}

	/** Apply image crop, effects, and alt text for picture/image elements. */
	protected applyImageProperties(shape: XmlObject, el: PptxElement, ctx: SaveSlideContext): void {
		if (el.type === 'media') {
			const blip = readPictureBlipFill(shape);
			this.applyImageCropToBlipFill(blip, { ...el, type: 'picture' });
			if (el.imageEffects) this.applyImageEffectsToBlip(blip, el.imageEffects);
			return;
		}
		if (el.type !== 'picture' && el.type !== 'image') {
			return;
		}
		const pictureBlipFill = readPictureBlipFill(shape);
		this.applyImageCropToBlipFill(pictureBlipFill, el);
		if (el.rawXml) {
			applyExistingPictureLayout(pictureBlipFill, el, this.pictureFillSaveContext(el, ctx));
		}
		const source =
			el.imageEffects?.backgroundRemoval && el.originalPictureData
				? this.parseDataUrlToBytes(el.originalPictureData)
				: undefined;
		const effects = source
			? { ...el.imageEffects, originalImageRelId: this.embedEditedPictureBytes(source, ctx) }
			: el.imageEffects;
		this.applyImageEffectsToBlip(pictureBlipFill, effects);
		const cNvPrNode = (shape?.['p:nvPicPr'] as XmlObject | undefined)?.['p:cNvPr'] as
			| XmlObject
			| undefined;
		if (cNvPrNode) {
			const altText = String((el as PptxImageLikeElement).altText || '').trim();
			if (altText.length > 0) {
				cNvPrNode['@_descr'] = altText;
			} else {
				delete cNvPrNode['@_descr'];
			}
		}
	}

	/** Apply geometry preset or custom paths to spPr. */
	protected applyGeometryUpdate(shape: XmlObject, el: PptxElement): void {
		if (!hasShapeProperties(el)) {
			return;
		}
		// `<p:spPr/>` parses to the empty STRING, which a truthiness test reads as
		// absent; the custom-geometry write below then vanished, so a shape edited
		// into a freeform saved with its original geometry. See `ensureXmlChild`.
		const spPr = ensureXmlChild(shape, 'p:spPr');
		if (!spPr || !shouldWritePictureGeometry(el, spPr)) {
			return;
		}
		const elWithPaths = el as ShapePptxElement | ImagePptxElement | PicturePptxElement;
		if (elWithPaths.customGeometryPaths && elWithPaths.customGeometryPaths.length > 0) {
			delete spPr['a:prstGeom'];
			// Re-derives a:pathLst from raw XML at the current shapeAdjustments so
			// it agrees with the a:avLst write below; see buildSaveTimeCustomGeometryXml.
			const custGeomXml = buildSaveTimeCustomGeometryXml(elWithPaths, el.shapeAdjustments);
			// Edited custGeom adjust handles live in `shapeAdjustments`; write them
			// back into `a:avLst` so the freeform keeps its dragged handle values.
			spPr['a:custGeom'] = applyCustomGeometryGuideOverrides(custGeomXml, el.shapeAdjustments);
		} else if (spPr['a:prstGeom']) {
			const presetGeometry =
				el.type === 'connector'
					? this.normalizePresetGeometry(el.shapeType || 'straightConnector1')
					: this.normalizePresetGeometry(el.shapeType);
			const prstGeom = spPr['a:prstGeom'] as XmlObject;
			if (prstGeom['@_prst'] !== presetGeometry) {
				// The retained guides belong to the previous preset.
				prstGeom['a:avLst'] = avLstForPreset(prstGeom['a:avLst'], presetGeometry);
			}
			prstGeom['@_prst'] = presetGeometry;
			if (el.shapeAdjustments) {
				// A `<a:gd>` name PowerPoint doesn't recognise for the RESOLVED preset
				// (e.g. `adj1` on `homePlate`, which only defines `adj`) makes the
				// whole file unopenable ("The file or directory is corrupted and
				// unreadable", 0x80070570), COM-verified, even though the XML is
				// otherwise schema-valid. `shapeAdjustments` is caller-supplied
				// (`ShapeBuilder.adjustments()` takes an arbitrary record with no
				// guardrails), so it must be filtered to this preset's real guide
				// names before it reaches the saved file; see
				// `filterValidShapeAdjustmentEntries` for the COM evidence.
				const entries = filterValidShapeAdjustmentEntries(presetGeometry, el.shapeAdjustments);
				if (entries.length < Object.keys(el.shapeAdjustments).length) {
					this.compatibilityService.reportWarning({
						code: 'SAVE_SHAPE_ADJUSTMENT_INVALID_GUIDE',
						message: `Shape '${el.id}' (preset '${presetGeometry}') had one or more shapeAdjustments keys that are not valid adjustment guides for this preset; they were dropped to avoid producing a file PowerPoint cannot open.`,
						scope: 'save',
						elementId: el.id,
					});
				}
				if (entries.length > 0) {
					prstGeom['a:avLst'] = {
						'a:gd': entries.map(([name, value]) => ({
							'@_name': name,
							'@_fmla': `val ${Math.round(value)}`,
						})),
					};
				} else if (!prstGeom['a:avLst']) {
					prstGeom['a:avLst'] = {};
				}
			} else if (!prstGeom['a:avLst']) {
				prstGeom['a:avLst'] = {};
			}
		}
	}

	protected bindCopiedPicture(
		el: PptxImageLikeElement,
		shape: XmlObject | undefined,
		ctx: SaveSlideContext,
	): XmlObject | undefined {
		if (
			!shape ||
			!el.relationshipSourcePath ||
			el.relationshipSourcePath === ctx.slide.id ||
			el.imageDataEdited
		)
			return shape;
		const blip = childByLocalName(readPictureBlipFill(shape), 'blip');
		if (!blip || typeof blip['@_r:link'] === 'string') return shape;
		const rasterId = blip['@_r:embed'];
		const rasterPath = typeof rasterId === 'string' ? el.imagePath : undefined;
		if (rasterId && (!rasterPath || !this.zip.file(rasterPath))) return shape;

		const svg = el.svgPath ? embeddedSvgBlip(blip) : undefined;
		if (el.svgPath && (!svg || !this.zip.file(el.svgPath))) return shape;

		const id = rasterPath ? this.relationshipForCopiedImage(rasterPath, ctx) : undefined;
		if (!el.svgPath)
			return !id || id === rasterId ? shape : (rebindPictureBlip(shape, id) ?? shape);
		const svgId = this.relationshipForCopiedImage(el.svgPath, ctx);
		if (id === rasterId && svgId === svg?.['@_r:embed']) return shape;

		// Keep the original SVG extension, optional raster fallback and any unrelated blip metadata.
		const copy = structuredClone(shape);
		const copyBlip = childByLocalName(readPictureBlipFill(copy), 'blip')!;
		if (id) copyBlip['@_r:embed'] = id;
		embeddedSvgBlip(copyBlip)!['@_r:embed'] = svgId;
		return copy;
	}

	private relationshipForCopiedImage(path: string, ctx: SaveSlideContext): string {
		const related = ctx.slideRelationships.find(
			(rel) =>
				isSameRelationshipType(rel['@_Type'], ctx.slideImageRelationshipType) &&
				typeof rel['@_Target'] === 'string' &&
				rel['@_TargetMode'] !== 'External' &&
				resolvePartPath(ctx.slide.id, rel['@_Target']) === path,
		)?.['@_Id'];
		return typeof related === 'string' ? related : this.addSlideImageRelationship(path, ctx);
	}

	/** Embed image data and create relationships for picture/image elements. */
	protected processImageEmbedding(
		el: PptxImageLikeElement,
		shape: XmlObject | undefined,
		ctx: SaveSlideContext,
	): XmlObject | undefined {
		const parsedImage = this.parseDataUrlToBytes(
			(el.imageDataEdited && el.imageSourceData) || el.imageData!,
		);
		if (parsedImage) {
			if (el.imageDataEdited) {
				const relationshipId = this.embedEditedPictureBytes(parsedImage, ctx);
				const edited = shape && rebindPictureBlip(shape, relationshipId);
				if (edited) {
					this.embedNewSvgVariant(el, edited, ctx);
					return edited;
				}
				const picture = this.createPictureXml(el, relationshipId);
				this.embedNewSvgVariant(el, picture, ctx);
				const blipFill = readPictureBlipFill(picture);
				if (blipFill) applyNewPictureLayout(blipFill, el, this.pictureFillSaveContext(el, ctx));
				return picture;
			}
			const use = ctx.saveSession.media.use(el.imagePath, ctx.slide.id, el.imageData!);
			const targetImagePath = use || shape ? el.imagePath : undefined;
			if (!targetImagePath) {
				// A new picture: identical bytes share one media part (and, on one
				// slide, one relationship) instead of a copy per picture.
				shape = this.createPictureXml(el, this.embedEditedPictureBytes(parsedImage, ctx));
				this.embedNewSvgVariant(el, shape, ctx);
				const blipFill = shape['p:blipFill'] as XmlObject | undefined;
				if (blipFill) {
					applyNewPictureLayout(blipFill, el, this.pictureFillSaveContext(el, ctx));
				}
				return shape;
			}
			if (use !== 'keep') {
				// Never write bytes of one format into a file with a different
				// extension. EMF/WMF parts are converted to PNG data URLs at
				// load time so the browser can render them; if we blindly wrote
				// those PNG bytes back to `image*.emf`, PowerPoint's GDI
				// metafile parser would reject the PNG signature with
				// ERROR_FILE_CORRUPT (0x80070570) and show the repair dialog.
				// The original metafile bytes are still in the zip from load,
				// so skipping the overwrite preserves them verbatim.
				const targetExt = targetImagePath.toLowerCase().match(/\.(?<ext>[^./\\]+)$/u)?.groups?.[
					'ext'
				];
				const parsedExt = parsedImage.extension.toLowerCase();
				const extensionMismatch =
					targetExt !== undefined &&
					targetExt !== parsedExt &&
					!(targetExt === 'jpg' && parsedExt === 'jpeg') &&
					!(targetExt === 'jpeg' && parsedExt === 'jpg');
				if (!extensionMismatch) {
					if (shape && !use) {
						// Other bytes under the name of a part that is not this picture's alone.
						// `imagePath` keeps naming the part `rawXml` shows, or the next save would write
						// the new part and still show that one.
						const relationshipId = this.embedEditedPictureBytes(parsedImage, ctx);
						return rebindPictureBlip(shape, relationshipId) ?? shape;
					}
					this.zip.file(targetImagePath, parsedImage.bytes);
				}
			}
			return shape;
		}
		// Another loaded picture took the place of this one: both show the one part.
		const loadedPath = el.imageDataEdited && this.backgroundImagePartPath(el.imageData!);
		if (shape && loadedPath) {
			return rebindPictureBlip(shape, this.relationshipForCopiedImage(loadedPath, ctx)) ?? shape;
		}
		if (!(el.imagePath && this.blobUrlCache.has(el.imageData!))) {
			// In browsers a loaded image is shown through a blob: URL this handler minted for its
			// own package part (`createImageUrl`). Its bytes are unchanged and already in the
			// package at `imagePath`, so there is nothing to embed and nothing to warn about.
			this.compatibilityService.reportWarning({
				code: 'SAVE_IMAGE_PAYLOAD_UNSUPPORTED',
				message:
					'Image payload could not be converted to an embedded media part. Original image linkage was preserved when possible.',
				scope: 'save',
				slideId: ctx.slide.id,
				elementId: el.id,
			});
		}
		return shape;
	}

	/** Add an image relationship from the slide to `mediaPath`; its id. */
	private addSlideImageRelationship(mediaPath: string, ctx: SaveSlideContext): string {
		const relationshipId = ctx.slideRelationshipRegistry.nextRelationshipId();
		ctx.slideRelationships.push({
			'@_Id': relationshipId,
			'@_Type': ctx.slideImageRelationshipType,
			'@_Target': relativePartTarget(ctx.slide.id, mediaPath),
		});
		return relationshipId;
	}

	protected embedEditedPictureBytes(
		image: { bytes: Uint8Array; extension: string },
		ctx: SaveSlideContext,
	): string {
		const path = ctx.saveSession.mediaPathForContent(image.bytes, image.extension);
		return this.relationshipForCopiedImage(path, ctx);
	}

	/** What the picture-fill writers need, bound to `el` on the slide being saved. */
	protected pictureFillSaveContext(el: PptxElement, ctx: SaveSlideContext): PictureFillSaveContext {
		return {
			emuPerPx: PptxHandlerRuntime.EMU_PER_PX,
			parse: (xml) => this.parser.parse(xml) as XmlObject,
			embed: (dataUrl) => {
				const embedded = this.embeddedFills.get(ctx.slideRelationshipRegistry)?.get(dataUrl);
				if (embedded) return embedded;
				const parsed = this.parseDataUrlToBytes(dataUrl);
				if (parsed) {
					const id = this.embedEditedPictureBytes(parsed, ctx);
					const ids = this.embeddedFills.get(ctx.slideRelationshipRegistry) ?? new Map();
					this.embeddedFills.set(ctx.slideRelationshipRegistry, ids.set(dataUrl, id));
					return id;
				}
				// In browsers a loaded picture is shown through a blob: URL; its part is still here.
				const loadedPath = this.backgroundImagePartPath(dataUrl);
				return loadedPath && this.relationshipForCopiedImage(loadedPath, ctx);
			},
			warn: (code, message) =>
				this.compatibilityService.reportWarning({
					code,
					message,
					scope: 'element',
					slideId: ctx.slide.id,
					elementId: el.id,
				}),
		};
	}

	/**
	 * For a new or changed SVG picture (`svgData` without a part yet), write the SVG part
	 * and point the blip's `asvg:svgBlip` extension at it; the blip itself
	 * embeds the raster (`imageData`).
	 */
	private embedNewSvgVariant(
		el: PptxImageLikeElement,
		picture: XmlObject,
		ctx: SaveSlideContext,
	): void {
		const svgData = (el as { svgData?: string; svgPath?: string }).svgData;
		if (!svgData || (el as { svgPath?: string }).svgPath) {
			return;
		}
		const parsed = this.parseDataUrlToBytes(svgData);
		if (!parsed || parsed.extension.toLowerCase() !== 'svg') {
			return;
		}
		addSvgBlipExtension(
			picture,
			this.embedEditedPictureBytes({ bytes: parsed.bytes, extension: 'svg' }, ctx),
		);
	}

	/** Embed media data and manage relationships for media elements. */
	protected processMediaEmbedding(
		mediaElement: MediaPptxElement,
		shape: XmlObject | undefined,
		ctx: SaveSlideContext,
	): XmlObject | undefined {
		const hadShape = !!shape;
		const mediaType = mediaElement.mediaType === 'audio' ? 'audio' : 'video';
		const originalReference = parseDrawingMediaReference(getMediaReferenceContainer(shape));
		let mediaRelationshipId =
			originalReference?.relationshipId ??
			this.slideMediaRelationshipBuilder.getMediaRelationshipIdFromShape(shape);
		const relTypes = {
			media: shape ? ctx.slideMediaRelationshipType : P14_MEDIA_RELATIONSHIP_TYPE,
			video: ctx.slideVideoRelationshipType,
			audio: ctx.slideAudioRelationshipType,
		};
		const existingRel = mediaRelationshipId
			? ctx.slideRelationships.find((rel) => rel?.['@_Id'] === mediaRelationshipId)
			: undefined;
		const existingRelTarget =
			typeof existingRel?.['@_Target'] === 'string' ? existingRel['@_Target'].trim() : undefined;
		const existingRelIsExternal = existingRel?.['@_TargetMode'] === 'External';
		const existingResolvedPath = existingRelTarget
			? existingRelIsExternal
				? existingRelTarget
				: resolvePartPath(ctx.slide.id, existingRelTarget)
			: undefined;
		let p14EmbedRelationshipId: string | null | undefined;
		let retargetedReference = false;

		if (
			typeof mediaElement.mediaData === 'string' &&
			!mediaElement.isLinked &&
			!(shape && mediaElement.mediaPath && this.zip.file(mediaElement.mediaPath))
		) {
			const parsedMedia =
				ctx.resolvedMediaBytes.get(mediaElement.id) ??
				this.parseDataUrlToBytes(mediaElement.mediaData);
			if (parsedMedia) {
				let targetMediaPath = mediaElement.mediaPath;
				const use = ctx.saveSession.media.use(
					targetMediaPath,
					ctx.slide.id,
					mediaElement.mediaData,
				);
				if (!shape && !use && isSharedSlide(ctx.slide)) {
					targetMediaPath = ctx.saveSession.clipPathForContent(
						parsedMedia.bytes,
						parsedMedia.extension,
						mediaType,
					);
				} else {
					if (!targetMediaPath || !use) {
						targetMediaPath = ctx.saveSession.nextMediaPath(parsedMedia.extension, mediaType);
					}
					if (use !== 'keep') this.zip.file(targetMediaPath, parsedMedia.bytes);
				}
				const relationshipTarget = targetMediaPath.replace(/^ppt\//u, '../');
				mediaRelationshipId = shape
					? ctx.slideRelationshipRegistry.ownRelationshipId(mediaRelationshipId, relTypes.media)
					: ctx.slideRelationshipRegistry.relationshipIdFor(relTypes.media, relationshipTarget);
				// The new picture also gets a separate DrawingML video/audio
				// relationship for its legacy r:link, created below.
				ctx.slideRelationshipRegistry.upsertRelationship(
					mediaRelationshipId,
					relTypes.media,
					relationshipTarget,
				);
				if (!shape) {
					shape = this.createMediaPicture(
						mediaElement,
						relationshipTarget,
						mediaRelationshipId,
						ctx,
					);
				} else if (getMediaReferenceContainer(shape)) {
					applyDrawingMediaReference(
						getMediaReferenceContainer(shape)!,
						{
							...mediaElement,
							mediaReferenceKind:
								mediaElement.mediaReferenceKind ??
								originalReference?.kind ??
								(mediaType === 'audio' ? 'audioFile' : 'videoFile'),
						},
						mediaRelationshipId,
					);
					if (shape['p:nvPicPr']) {
						p14EmbedRelationshipId = ctx.slideRelationshipRegistry.relationshipIdFor(
							P14_MEDIA_RELATIONSHIP_TYPE,
							relationshipTarget,
						);
					}
					retargetedReference = true;
				} else {
					this.slideMediaRelationshipBuilder.ensureGraphicFrameMediaReference(
						shape,
						mediaType,
						mediaRelationshipId,
					);
					retargetedReference = true;
				}
				mediaElement.mediaPath = targetMediaPath;
				mediaElement.isLinked = false;
				mediaElement.mediaMimeType =
					this.getMediaMimeType(targetMediaPath) || mediaElement.mediaMimeType;
			} else {
				this.compatibilityService.reportWarning({
					code: 'SAVE_MEDIA_PAYLOAD_UNSUPPORTED',
					message:
						'Media payload could not be converted to an embedded media part. Original media linkage was preserved when possible.',
					scope: 'save',
					slideId: ctx.slide.id,
					elementId: mediaElement.id,
				});
			}
		} else if (
			typeof mediaElement.mediaPath === 'string' &&
			mediaElement.mediaPath.trim().length > 0
		) {
			const desiredPath = mediaElement.mediaPath.trim();
			const wantsExternal = mediaElement.isLinked === true || isExternalTarget(desiredPath);
			if (wantsExternal) {
				if (!isSafeExternalMediaUrl(desiredPath)) {
					this.compatibilityService.reportWarning({
						code: 'SAVE_MEDIA_EXTERNAL_URL_UNSAFE',
						message:
							'External media URL must use http:// or https:// with a valid host. Original media linkage was preserved when possible.',
						scope: 'save',
						slideId: ctx.slide.id,
						elementId: mediaElement.id,
					});
					if (!shape) {
						return undefined;
					}
				} else {
					const pathRelType = this.slideMediaRelationshipBuilder.resolveMediaRelationshipType(
						mediaType,
						relTypes,
					);
					if (!shape || !existingRelIsExternal || existingRelTarget !== desiredPath) {
						const existingExternal = ctx.slideRelationships.find(
							(rel) =>
								isSameRelationshipType(rel?.['@_Type'], pathRelType) &&
								rel?.['@_TargetMode'] === 'External' &&
								String(rel?.['@_Target'] ?? '').trim() === desiredPath,
						);
						mediaRelationshipId =
							typeof existingExternal?.['@_Id'] === 'string'
								? existingExternal['@_Id']
								: ctx.slideRelationshipRegistry.nextRelationshipId();
						ctx.slideRelationshipRegistry.upsertRelationship(
							mediaRelationshipId,
							pathRelType,
							desiredPath,
							'External',
						);
						if (!shape) {
							shape = this.createMediaPicture(
								{ ...mediaElement, isLinked: true },
								desiredPath,
								mediaRelationshipId,
								ctx,
							);
						} else {
							const effectiveElement: MediaPptxElement = {
								...mediaElement,
								isLinked: true,
								mediaReferenceKind:
									mediaElement.mediaReferenceKind ??
									originalReference?.kind ??
									(mediaType === 'audio' ? 'audioFile' : 'videoFile'),
							};
							if (getMediaReferenceContainer(shape)) {
								applyDrawingMediaReference(
									getMediaReferenceContainer(shape)!,
									effectiveElement,
									mediaRelationshipId,
								);
							} else {
								this.slideMediaRelationshipBuilder.ensureGraphicFrameMediaReference(
									shape,
									mediaType,
									mediaRelationshipId,
								);
							}
							p14EmbedRelationshipId = null;
							retargetedReference = true;
						}
					}
					mediaElement.isLinked = true;
					mediaElement.mediaPath = desiredPath;
					mediaElement.mediaMimeType =
						this.getMediaMimeType(desiredPath) || mediaElement.mediaMimeType;
				}
			} else if (!shape) {
				const relationshipTarget = desiredPath.replace(/^ppt\//u, '../');
				mediaRelationshipId ||= ctx.slideRelationshipRegistry.nextRelationshipId();
				ctx.slideRelationshipRegistry.upsertRelationship(
					mediaRelationshipId,
					relTypes.media,
					relationshipTarget,
				);
				shape = this.createMediaPicture(mediaElement, relationshipTarget, mediaRelationshipId, ctx);
			} else {
				const resolvedInternalPath = desiredPath.startsWith('ppt/')
					? desiredPath
					: resolvePartPath(ctx.slide.id, desiredPath);
				if (existingRelIsExternal || existingResolvedPath !== resolvedInternalPath) {
					const relationshipTarget = relativePartTarget(ctx.slide.id, resolvedInternalPath);
					const pathRelType = this.slideMediaRelationshipBuilder.resolveMediaRelationshipType(
						mediaType,
						relTypes,
					);
					mediaRelationshipId = ctx.slideRelationshipRegistry.relationshipIdFor(
						pathRelType,
						relationshipTarget,
					);
					const effectiveElement: MediaPptxElement = {
						...mediaElement,
						isLinked: false,
						mediaReferenceKind:
							mediaElement.mediaReferenceKind ??
							originalReference?.kind ??
							(mediaType === 'audio' ? 'audioFile' : 'videoFile'),
					};
					if (getMediaReferenceContainer(shape)) {
						applyDrawingMediaReference(
							getMediaReferenceContainer(shape)!,
							effectiveElement,
							mediaRelationshipId,
						);
					} else {
						this.slideMediaRelationshipBuilder.ensureGraphicFrameMediaReference(
							shape,
							mediaType,
							mediaRelationshipId,
						);
					}
					if (shape['p:nvPicPr']) {
						p14EmbedRelationshipId = ctx.slideRelationshipRegistry.relationshipIdFor(
							P14_MEDIA_RELATIONSHIP_TYPE,
							relationshipTarget,
						);
					}
					retargetedReference = true;
					mediaElement.isLinked = false;
					mediaElement.mediaPath = resolvedInternalPath;
					mediaElement.mediaMimeType =
						this.getMediaMimeType(resolvedInternalPath) || mediaElement.mediaMimeType;
				}
			}
		}
		if (!shape && mediaElement.mediaReferenceKind === 'audioCd') {
			shape = this.createMediaGraphicFrameXml(mediaElement, '');
		}
		const referenceContainer = getMediaReferenceContainer(shape);
		if (
			referenceContainer &&
			!retargetedReference &&
			(originalReference || mediaElement.mediaReferenceKind === 'audioCd')
		) {
			applyDrawingMediaReference(referenceContainer, mediaElement, mediaRelationshipId);
		}
		const nv =
			shape && ensureXmlChild(shape, shape['p:nvPicPr'] ? 'p:nvPicPr' : 'p:nvGraphicFramePr');
		const properties = nv && ensureXmlChild(nv, 'p:nvPr');
		if (properties) mergeMediaP14Extensions(properties, mediaElement, p14EmbedRelationshipId);
		if (nv && properties && shape?.['p:nvPicPr']) {
			nv['p:nvPr'] = reorderObjectKeys(properties, [
				'p:ph',
				'a:audioCd',
				'a:wavAudioFile',
				'a:audioFile',
				'a:videoFile',
				'a:quickTimeFile',
				'p:custDataLst',
				'p:extLst',
			]);
		}
		// A new picture has its poster already.
		if (hadShape && shape?.['p:nvPicPr'] && !mediaElement.posterFramePath) {
			const poster = this.posterBytes(mediaElement);
			if (poster) {
				shape = rebindPictureBlip(shape, this.embedPoster(poster, ctx)) ?? shape;
			}
		}
		return shape;
	}

	private posterBytes({ posterFrameData }: MediaPptxElement) {
		const poster = posterFrameData ? this.parseDataUrlToBytes(posterFrameData) : null;
		return poster && ['png', 'jpg', 'jpeg'].includes(poster.extension) ? poster : undefined;
	}

	private embedPoster(
		poster: { bytes: Uint8Array; extension: string },
		ctx: SaveSlideContext,
	): string {
		const path = ctx.saveSession.mediaPathForContent(poster.bytes, poster.extension);
		if (isSharedSlide(ctx.slide)) noteClipPart(this.zip, path);
		return this.relationshipForCopiedImage(path, ctx);
	}

	private createMediaPicture(
		media: MediaPptxElement,
		target: string,
		relationshipId: string,
		ctx: SaveSlideContext,
	): XmlObject {
		const poster = this.posterBytes(media) ?? this.parseDataUrlToBytes(TRANSPARENT_PNG_DATA_URL)!;
		const picture = this.createPictureXml(
			{ ...media, type: 'picture' },
			this.embedPoster(poster, ctx),
		);
		const nv = ensureXmlChild(picture, 'p:nvPicPr')!;
		const nvPr = ensureXmlChild(nv, 'p:nvPr')!;
		const audio = media.mediaType === 'audio';
		const legacyId = media.isLinked
			? relationshipId
			: ctx.slideRelationshipRegistry.relationshipIdFor(
					audio ? ctx.slideAudioRelationshipType : ctx.slideVideoRelationshipType,
					target,
				);
		applyDrawingMediaReference(
			nvPr,
			{
				...media,
				mediaReferenceKind: media.mediaReferenceKind ?? (audio ? 'audioFile' : 'videoFile'),
			},
			legacyId,
		);
		if (media.extensionXml?.length) {
			nvPr['p:extLst'] = { 'p:ext': media.extensionXml.map(({ xml }) => xml) };
		}
		mergeMediaP14Extensions(nvPr, media, media.isLinked ? undefined : relationshipId);
		const cNvPr = ensureXmlChild(nv, 'p:cNvPr');
		const shapeId = ctx.connectorShapeIds?.get(media.id);
		if (cNvPr && shapeId) cNvPr['@_id'] = shapeId;
		return picture;
	}
}
