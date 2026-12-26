import { createOfficeGuid } from '../../../../crypto/uuid';
import { relationshipsPartFor } from '../../../../opc/relationships';
import { saveEnvironmentOf } from '../../../../opc/reproducible';
import { remapEditorAnimationsToShapeIds, resolveConnectorShapeIds } from '../../services';
import { pruneRawTiming, shapeTreeIds } from '../../services/animation-raw-timing-prune';
import { paragraphRangesForAnimations } from '../../services/animation-paragraph-ranges';
import { writeCommonSlideDataName } from '../../services/slide-name';
import { XmlObject, PptxComment, PptxSlide } from '../../types';
import type { MediaPptxElement, PptxElement, PptxElementAnimation } from '../../types';
import type { AlternateContentBlock } from '../../utils';
import { applyActiveXControlsToSlide, SHAPE_TREE_ELEMENT_TAGS } from '../../utils';
import { usesModernCommentFormat } from '../../utils/comment-thread-format';
import { saveModernSlideComments } from '../../utils/modern-comment-package';
import { MODERN_COMMENT_RELATIONSHIP } from '../../utils/modern-comment-xml';
import { canNamePartsOf } from '../../utils/package-fingerprint';
import { slideBackgroundGradientToWrite } from '../../utils/slide-background-gradient';
import { saveSlideSynchronization } from '../../utils/slide-synchronization';
import { buildClrMapOverrideXml } from '../../utils/theme-override-utils';
import { isSharedSlide } from '../../utils/shared-model';
import { PptxSlideRelationshipRegistry, PptxShapeIdValidator } from '../builders';
import type { PptxSaveState, IPptxSlideRelationshipRegistry } from '../builders';
import type { PptxSaveConstants } from '../factories';
import {
	collectAlternateContentByIdentity,
	resolveAlternateContentBlock,
} from './alternate-content-identity';
import { keepRefusedCommentParts, refusedPartWarning } from './refused-parts';
import {
	slideBackgroundIsPurelyInherited,
	slideBackgroundOrigin,
} from './authored-slide-background';
import type { AuthoredSlideBackground } from './authored-slide-background';
import {
	originUnderPaint,
	originWithInlineBackground,
	ownsBlipPicture,
	slideWithPackageBackground,
} from './shared-slide-background';
import { visitMarkupRelationships } from './element-relationship-ids';
import { giveElementsOwnMarkup } from './element-save-source';
import { relativePartTarget } from './chart-part-registration';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveElementWriter';
import { hasPendingOleEdits } from './PptxHandlerRuntimeSaveOleContent';
import type { SlideShapeCollectors, SaveSlideContext } from './PptxHandlerRuntimeSaveElementWriter';
import { inheritedPartContext, type InheritedPartContext } from './inherited-element-parts';
import { noteShownPictures } from './save-picture-media';
import { applyShapeIdMapToSlide } from './save-structural-id-gate';
import { fingerprintSlide, slideMatchesFingerprint } from './slide-fingerprint';
import type { SlideFingerprintPass } from './slide-fingerprint';
import { updateSlideLayoutRelationship } from './slide-layout-relationship';
import { buildOrderedSlideXml, SpTreeChildOrderTracker } from './slide-save-xml-order';
import { reconcileSlideTiming } from './slide-timing-reconcile';
import { reconcileSlideTransition } from './slide-transition-reconcile';
import {
	ensureA16NamespaceOnSlideRoot,
	slideContainsA16Element,
	ensureMathNamespaceOnSlideRoot,
	slideContainsMathElement,
} from './table-structural-ops';
import { at } from '../../../../geometry/indexed';

const shapeIdValidator = new PptxShapeIdValidator();

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	protected resolveModernCommentAuthorId(comment: PptxComment): string {
		const requestedId = String(comment.authorId || '').trim();
		if (requestedId && this.modernCommentAuthors.has(requestedId)) {
			return requestedId;
		}
		const name = String(comment.author || (requestedId ? `Author ${requestedId}` : 'User')).trim();
		const existing = Array.from(this.modernCommentAuthors.values()).find(
			(author) => author.name === name,
		);
		const id = requestedId || existing?.id || this.createModernCommentAuthorId();
		if (!this.modernCommentAuthors.has(id)) {
			const initials = name
				.split(/\s+/)
				.filter(Boolean)
				.slice(0, 2)
				.map((token) => at(token, 0).toUpperCase())
				.join('');
			this.modernCommentAuthors.set(id, {
				id,
				name,
				initials: initials || 'U',
				userId: name,
				providerId: 'None',
			});
		}
		comment.authorId = id;
		return id;
	}

	protected nextModernCommentPartPath(): string {
		let index = 1;
		while (this.zip.file(`ppt/comments/modernComment${index}.xml`)) {
			index += 1;
		}
		return `ppt/comments/modernComment${index}.xml`;
	}

	/** A new author's GUID, from the save's id source (random unless reproducible). */
	private createModernCommentAuthorId(): string {
		return createOfficeGuid(saveEnvironmentOf(this.zip).ids);
	}

	/**
	 * Can this slide keep the bytes already in the archive?
	 *
	 * Re-serializing a slide is not free of consequence: the shape tree is
	 * rebuilt from the typed model, so inherited run properties get flattened
	 * into the runs, `mc:AlternateContent` envelopes are re-wrapped, and shape
	 * ids can be renumbered. Doing that to a slide the user never touched is
	 * pure loss, and it used to happen to every slide of every deck on every
	 * save because the `isDirty === false` guard below was never reachable.
	 *
	 * The eligibility rules, in the order they can bite:
	 *
	 * 1. `isDirty === true` is an explicit announcement from a mutation path
	 *    that does not go through the typed model (`applyLayoutToSlide`,
	 *    `merge-operations`), and always wins.
	 * 2. There has to BE something in the archive to keep. A slide created this
	 *    session has no cached XML and no ZIP entry, so it must be written.
	 * 3. Comment-bearing slides are always written. The save session prunes
	 *    every comment part that no slide claimed during this pass, so a
	 *    skipped slide would have its comment part deleted from under it and
	 *    `ppt/commentAuthors.xml` stripped. Everything else the session
	 *    collects (media paths, ink paths, slide numbers) is seeded from the
	 *    ZIP itself and only ever added to, so skipping is safe there.
	 * 4. Otherwise the fingerprint decides: unchanged model, unchanged bytes.
	 */
	protected canSkipSlideSave(slide: PptxSlide, pass?: SlideFingerprintPass): boolean {
		if (slide.isDirty === true || hasPendingOleEdits(slide.elements)) {
			return false;
		}
		if (!this.slideMap.has(slide.id) || !this.zip.file(slide.id)) {
			return false;
		}
		// The part names the layout that was applied since the last save, also when that was undone.
		if (this.relaidSlides.has(slide.id)) {
			return false;
		}
		if ((slide.comments?.length ?? 0) > 0 || slide.modernCommentPart !== undefined) {
			return false;
		}
		return (
			slide.isDirty === false || slideMatchesFingerprint(this.savedSlideFingerprints, slide, pass)
		);
	}

	/**
	 * Embed a newly-authored animation effect sound and mint its relationship.
	 *
	 * The animation panel's sound picker (stock gallery or custom file) stages
	 * the chosen sound as a pending `data:` URL on
	 * `PptxElementAnimation.soundData` (the same convention `imageData` /
	 * `mediaData` use for not-yet-embedded media). This writes the bytes into
	 * `ppt/media/`, registers an `audio` relationship for them (the type real
	 * PowerPoint itself uses for both `p:snd/@r:embed` and `p:sndTgt/@r:embed`,
	 * embedded or not), and rewrites the animation entry to reference the
	 * resolved `soundRId` / `soundPath` / `soundName` so
	 * `applySoundToEffectCTn` below emits the modern
	 * `p:audio/p:cMediaNode/p:sndTgt` sound node PowerPoint recognises back. A
	 * no-op for every entry that has no pending sound.
	 */
	protected async embedPendingAnimationSounds(
		animations: PptxElementAnimation[],
		ctx: {
			saveSession: PptxSaveState;
			slideRelationshipRegistry: IPptxSlideRelationshipRegistry;
			slideAudioRelationshipType: string;
		},
	): Promise<void> {
		for (const anim of animations) {
			if (!anim.soundData && (anim.soundRId || !anim.soundPath)) {
				continue;
			}
			const parsedSound = anim.soundData
				? this.parseDataUrlToBytes(anim.soundData)
				: await this.copyAnimationSound(anim.soundPath);
			delete anim.soundData;
			if (!parsedSound) {
				this.compatibilityService.reportWarning({
					code: 'SAVE_ANIMATION_SOUND_PAYLOAD_UNSUPPORTED',
					message:
						'Animation effect sound could not be converted to an embedded media part and was dropped.',
					scope: 'save',
					elementId: anim.elementId,
				});
				anim.soundRId = undefined;
				anim.soundPath = undefined;
				continue;
			}
			const targetPath = ctx.saveSession.nextMediaPath(parsedSound.extension, 'audio');
			this.zip.file(targetPath, parsedSound.bytes);
			const relationshipId = ctx.slideRelationshipRegistry.nextRelationshipId();
			const relationshipTarget = targetPath.replace(/^ppt\//u, '../');
			ctx.slideRelationshipRegistry.upsertRelationship(
				relationshipId,
				ctx.slideAudioRelationshipType,
				relationshipTarget,
			);
			anim.soundRId = relationshipId;
			anim.soundPath = targetPath;
		}
	}

	private async copyAnimationSound(path: string | undefined) {
		const media = path && /^ppt\/media\/[^/\\]+\.([a-z0-9]+)$/iu.exec(path);
		const extension = media ? media[1]?.toLowerCase() : undefined;
		const source = path && extension ? this.zip.file(path) : undefined;
		if (!source || !extension) return undefined;
		return { bytes: await source.async('uint8array'), extension };
	}

	/**
	 * The record to compare the background of a slide with. `recorded` is of the layout the slide had
	 * here: it can have another one by now, or be a slide that was never read here, and only its own
	 * XML says what it has then. The reader of layouts overrides this.
	 */
	protected async followedBackgroundOrigin(
		_slide: PptxSlide,
		recorded: AuthoredSlideBackground | undefined,
	): Promise<AuthoredSlideBackground | undefined> {
		return recorded;
	}

	/**
	 * Process a single slide during save: update slide XML, process elements,
	 * rebuild shape tree, and persist relationships.
	 */
	protected async processSlideForSave(
		slide: PptxSlide,
		saveSession: PptxSaveState,
		constants: PptxSaveConstants,
		slidePaths: readonly string[] = [],
	): Promise<void> {
		const xmlObj = this.slideMap.get(slide.id);
		if (!xmlObj) {
			return;
		}
		giveElementsOwnMarkup(slide.elements.filter(({ id }) => !this.isTemplateElementId(id)));

		const slideNode = (xmlObj['p:sld'] || {}) as XmlObject;
		if (slide.hidden) {
			slideNode['@_show'] = '0';
		} else {
			delete slideNode['@_show'];
		}
		// `@showMasterPhAnim` (CT_Slide, ECMA-376 §19.3.1.38): whether inherited
		// master placeholder animations replay on this slide. Only touched when
		// the typed model carries an explicit value; otherwise the attribute (if
		// any) survives untouched via the cached XmlObject passthrough.
		if (slide.showMasterPhAnim !== undefined) {
			slideNode['@_showMasterPhAnim'] = slide.showMasterPhAnim ? '1' : '0';
		}
		// `@showMasterSp` (CT_Slide, ECMA-376 §19.3.1.38): "Hide Background
		// Graphics" - whether the slide displays its inherited layout/master
		// decorative shapes. Only touched when the typed model carries an
		// explicit value; otherwise the attribute (if any) survives untouched
		// via the cached XmlObject passthrough.
		if (slide.showMasterShapes !== undefined) {
			slideNode['@_showMasterSp'] = slide.showMasterShapes ? '1' : '0';
		}
		slideNode['p:clrMapOvr'] = buildClrMapOverrideXml(slide.clrMapOverride);

		const spTree = this.ensureSlideTree(xmlObj);
		// `p:cSld/@name`: set or cleared from the model the same way the layout
		// writer handles a layout's name; `ensureSlideTree` guarantees `p:cSld`.
		writeCommonSlideDataName(slideNode['p:cSld'] as XmlObject | undefined, slide.name);

		// Relationships are resolved here, ahead of the transition and animation
		// timing blocks below, because a newly-authored effect sound
		// (`PptxElementAnimation.soundData`, a pending `data:` URL from the
		// animation panel's sound picker) needs a relationship id and a media
		// part BEFORE `buildTimingXml` runs (the only place `p:stSnd/@r:embed`
		// is written), and likewise a transition sound the user picked in the
		// ribbon needs one BEFORE `buildSlideTransitionXml` serializes
		// `p:sndAc/p:stSnd/p:snd/@r:embed`.
		const slideRelsPath = this.toSlideRelsPath(slide.id);
		const slideRelsXml = await this.zip.file(slideRelsPath)?.async('string');
		const slideRelsData: XmlObject = slideRelsXml
			? this.parser.parse(slideRelsXml)
			: {
					Relationships: {
						'@_xmlns': constants.relationshipsNamespace,
						Relationship: [],
					},
				};
		const slideRelsRoot = (slideRelsData['Relationships'] || {}) as XmlObject;
		if (!slideRelsRoot['@_xmlns']) {
			slideRelsRoot['@_xmlns'] = constants.relationshipsNamespace;
		}
		const slideRelationships = this.ensureArray(slideRelsRoot['Relationship']) as XmlObject[];
		const markupBefore = await this.zip.file(slide.id)?.async('string');
		noteShownPictures(this.shownPictures, slide.id, markupBefore, slideRelationships);
		updateSlideLayoutRelationship(
			slideRelationships,
			slide.layoutPath,
			constants.slideLayoutRelationshipType,
		);
		this.relaidSlides.delete(slide.id);
		const slideRelationshipRegistry: IPptxSlideRelationshipRegistry =
			new PptxSlideRelationshipRegistry({
				relationships: slideRelationships,
			});
		this.slideRelsMap.set(slide.id, slideRelationshipRegistry.toRelationshipMap());
		const keptComments = await keepRefusedCommentParts(
			this.zip,
			slideRelationships,
			(target) => this.resolveImagePath(slide.id, target),
			saveSession,
		);
		const reportKeptPart = (path: string) =>
			this.compatibilityService.reportWarning(refusedPartWarning(path, 'save', slide.id));
		// New comments of a format whose part cannot be read go to a new part.
		for (const format of ['legacy', 'modern'] as const) {
			const path = keptComments[format];
			const isNew = (comment: PptxComment) =>
				usesModernCommentFormat(comment) === (format === 'modern') &&
				(format === 'modern' || String(comment.text || '').trim() !== '');
			if (!path || !slide.comments?.some(isNew)) continue;
			reportKeptPart(path);
			delete keptComments[format];
			if (format === 'legacy')
				slideRelationshipRegistry.removeCommentRelationships(
					constants.slideCommentRelationshipType,
				);
			else slideRelationshipRegistry.removeRelationshipsByType(MODERN_COMMENT_RELATIONSHIP);
		}
		const existingCommentRelationship = keptComments.legacy
			? undefined
			: slideRelationshipRegistry.removeCommentRelationships(
					constants.slideCommentRelationshipType,
				);

		if (slide.transition !== undefined) {
			this.embedTransitionSound(slide.transition, {
				saveSession,
				slideRelationshipRegistry,
				slideAudioRelationshipType: constants.slideAudioRelationshipType,
				slideId: slide.id,
			});
			// `CT_Slide` allows ONE `p:transition`, and PowerPoint 2010+ keeps it
			// inside a slide-root `mc:AlternateContent` envelope whenever it
			// carries p14/p15/p159 markup. Assigning a direct child on top of
			// that envelope emitted the transition up to three times, after
			// `p:timing` and so out of schema sequence too.
			reconcileSlideTransition({
				slideNode,
				transitionNode: this.buildSlideTransitionXml(slide.transition),
				sourceNode: slide.transition.rawTransition,
				getLocalName: (key) => this.compatibilityService.getXmlLocalName(key),
			});
		}
		// Editor animations key their target by the positional `element.id`. On
		// save, rewrite those references to the target shape's native OOXML
		// `p:cNvPr/@id` (minting one for SDK-created shapes) so `p:spTgt/@spid`
		// and the `pptx:editorMeta` extension reference a shape id real
		// PowerPoint can bind, and so `reconcileAnimationTargets` can map them
		// back on the next load. Shapes are stamped with the same id below.
		if (slide.animations !== undefined) {
			// Resolve pending sounds on the model before remapping makes copies.
			await this.embedPendingAnimationSounds(slide.animations, {
				saveSession,
				slideRelationshipRegistry,
				slideAudioRelationshipType: constants.slideAudioRelationshipType,
			});
		}
		const knownShapeIds = this.slideShapeIds.get(slide.id) ?? new Set<string>();
		for (const id of shapeTreeIds(spTree).all) knownShapeIds.add(id);
		this.slideShapeIds.set(slide.id, knownShapeIds);
		// A new shape never takes the id of one that was deleted: the timing may still name that one,
		// and an undo brings it back.
		const reservedShapeId = [...knownShapeIds].reduce((max, id) => {
			const value = Number(id);
			return Number.isSafeInteger(value) && value <= 0xffffffff ? Math.max(max, value) : max;
		}, this.maxCnvPrId(spTree));
		let triggersLost = 0;
		const shapeIdAnimations =
			slide.animations !== undefined
				? remapEditorAnimationsToShapeIds(
						slide.elements,
						slide.animations,
						reservedShapeId,
						() => (triggersLost += 1),
					)
				: undefined;
		if (shapeIdAnimations !== undefined) {
			this.applyEditorAnimations(slideNode, shapeIdAnimations);
		}
		// An EMPTY list must still reach the writer: it is how "the user deleted
		// the last effect" gets to `p:timing`. Gating on a non-empty list left the
		// removed effect in the file forever, still playing in PowerPoint.
		// `p:timing` may live inside a slide-root `mc:AlternateContent` envelope
		// (any tree using p14 markup, e.g. a media-bookmark trigger), so it is
		// written through `reconcileSlideTiming` rather than assigned: that keeps
		// exactly one copy and re-envelopes a tree that needs it.
		let timingToWrite: XmlObject | undefined;
		if (shapeIdAnimations !== undefined) {
			// When rawTiming exists, surgical update preserves complex structures
			const generatedTiming = this.animationWriteService.buildTimingXml(
				shapeIdAnimations,
				slide.rawTiming,
				paragraphRangesForAnimations(slide.elements, slide.animations ?? [], shapeIdAnimations),
			);
			timingToWrite = generatedTiming ?? slide.rawTiming;
		} else {
			timingToWrite = slide.rawTiming;
		}
		const nativeShapeIds = resolveConnectorShapeIds(slide.elements, reservedShapeId);
		timingToWrite = this.applyMediaTimingToRawTiming(timingToWrite, slide.elements, nativeShapeIds);
		if (timingToWrite || slide.rawTiming) {
			reconcileSlideTiming({
				slideNode,
				timingNode: timingToWrite,
				sourceNode: slide.rawTiming,
				getLocalName: (key) => this.compatibilityService.getXmlLocalName(key),
			});
		}
		xmlObj['p:sld'] = slideNode;

		await saveSlideSynchronization({
			zip: this.zip,
			parser: this.parser,
			writer: this.builder,
			slide,
			relationships: slideRelationships,
			nextRelationshipId: () => slideRelationshipRegistry.nextRelationshipId(),
			relationshipType: constants.slideSyncRelationshipType,
			contentType: constants.slideSyncContentType,
			refused: reportKeptPart,
		});

		// A room names an unedited background by its package path, or may carry it inline
		// instead of this handler's object URL. Preserve the original XML or inheritance only
		// when it is still the same part, or the inline data holds exactly its bytes.
		// A slide that came back in a shared session is in a part of another name than it was read from.
		const recordedBackground =
			slideBackgroundOrigin(this, slide.id) ??
			slideBackgroundOrigin(this, this.slideParts.idOf(slide.id));
		const loadedBackground =
			!isSharedSlide(slide) && slideBackgroundIsPurelyInherited(recordedBackground, slide)
				? recordedBackground
				: await this.followedBackgroundOrigin(slide, recordedBackground);
		const backgroundSlide = await slideWithPackageBackground(
			slide,
			loadedBackground,
			(path) => this.getImageData(path),
			() => canNamePartsOf(slide, this.zipSaveSnapshot?.base),
		);
		const authoredBackground = originUnderPaint(
			await originWithInlineBackground(this.zip, loadedBackground, backgroundSlide.backgroundImage),
			backgroundSlide.backgroundColor,
		);

		await this.slideBackgroundBuilder.applyBackground({
			slideNode,
			slide: backgroundSlide,
			saveState: saveSession,
			relationshipRegistry: slideRelationshipRegistry,
			slideImageRelationshipType: constants.slideImageRelationshipType,
			authoredBackground,
			ownsBackgroundImage: (props) =>
				ownsBlipPicture(props, slideRelationships, constants.slideImageRelationshipType),
			bindBackgroundImages: (props) => {
				// Deleting a slide can remove or recycle every id in its fill, including the
				// editable source inside a picture effect. Bind by original target, never by id alone.
				const targets = authoredBackground?.pictureTargets;
				if (!targets) return true;
				const type = constants.slideImageRelationshipType;
				const embed = () =>
					((props['a:blipFill'] as XmlObject | undefined)?.['a:blip'] as XmlObject | undefined)?.[
						'@_r:embed'
					];
				const embedded = typeof embed() === 'string';
				visitMarkupRelationships(props, (node, key) => {
					const id = node[key] as string;
					const target = targets.get(id);
					if (
						target &&
						slideRelationships.some((rel) => rel['@_Id'] === id && rel['@_Target'] === target)
					)
						return;
					// Never recreate a lost external link or copy a stale relationship id.
					delete node[key];
					if (!target || key !== '@_r:embed' || this.externalRelsMap.get(slide.id)?.has(id)) return;
					const path = this.resolveImagePath(slide.id, target);
					if (!path.startsWith('ppt/media/') || !this.zip.file(path)) return;
					node[key] = slideRelationshipRegistry.relationshipIdFor(type, target);
				});
				return !embedded || typeof embed() === 'string';
			},
			resolveImageToBytes: (url) => this.resolveMediaToBytes(url),
			reportUnsupportedBackground: (imageUrl) =>
				this.compatibilityService.reportWarning({
					code: 'SAVE_BACKGROUND_IMAGE_UNSUPPORTED',
					message: `Slide background image could not be embedded and was preserved as-is or omitted: ${imageUrl.slice(0, 120)}`,
					scope: 'save',
					slideId: slide.id,
				}),
			buildBackgroundGradientFill: () => {
				const gradient = slideBackgroundGradientToWrite(slide);
				return gradient
					? this.buildGradientFillXml({ fillMode: 'gradient', ...gradient })
					: undefined;
			},
			reportUnsupportedGradient: () =>
				this.compatibilityService.reportWarning({
					code: 'SAVE_BACKGROUND_GRADIENT_UNSUPPORTED',
					message:
						'Slide background gradient has no structured form (backgroundGradientFill) matching its CSS gradient and could not be written; the slide was saved without a background of its own.',
					scope: 'save',
					slideId: slide.id,
				}),
		});

		if (existingCommentRelationship)
			this.slideCommentPartWriter.writeComments({
				slide,
				saveState: saveSession,
				existingCommentRelationship,
				relationshipRegistry: slideRelationshipRegistry,
				slideCommentRelationshipType: constants.slideCommentRelationshipType,
				zip: this.zip,
				xmlBuilder: this.builder,
				slideCommentsXmlFactory: this.slideCommentsXmlFactory,
				resolvePartPath: (slidePath, relationshipTarget) =>
					this.resolveImagePath(slidePath, relationshipTarget),
				conformance: constants.conformance,
			});
		if (!keptComments.modern)
			saveModernSlideComments({
				slide,
				zip: this.zip,
				xmlBuilder: this.builder,
				relationships: slideRelationshipRegistry,
				resolveAuthorId: (comment) => this.resolveModernCommentAuthorId(comment),
				emuPerPx: PptxHandlerRuntime.EMU_PER_PX,
				nextPartPath: () => this.nextModernCommentPartPath(),
			});

		await this.slideNotesPartUpdater.updateNotesPart({
			slide,
			relationshipRegistry: slideRelationshipRegistry,
			slideNotesRelationshipType: constants.slideNotesRelationshipType,
			readNotesParts: this.readNotesParts,
			zip: this.zip,
			parser: this.parser,
			xmlBuilder: this.builder,
			resolvePartPath: (slidePath, relationshipTarget) =>
				this.resolveImagePath(slidePath, relationshipTarget),
			updateNotesXmlText: (notesXmlObject, notesText, notesSegments, resolveLink) =>
				this.updateNotesXmlText(notesXmlObject, notesText, notesSegments, resolveLink),
			compatibilityReporter: this.compatibilityService,
		});

		// Pre-resolve non-data-URL media sources
		const resolvedMediaBytes = new Map<string, { bytes: Uint8Array; extension: string }>();
		for (const el of slide.elements) {
			if (el.type !== 'media') {
				continue;
			}
			const mediaElement = el as MediaPptxElement;
			if (
				typeof mediaElement.mediaData === 'string' &&
				!mediaElement.mediaData.startsWith('data:')
			) {
				try {
					const resolved = await this.resolveMediaToBytes(mediaElement.mediaData);
					if (resolved) {
						resolvedMediaBytes.set(mediaElement.id, resolved);
					}
				} catch {
					console.warn(`[pptx-save] Failed to resolve media URL for element ${mediaElement.id}`);
				}
			}
		}

		await saveSession.media.prepare(slide.elements, slide.id, (data) =>
			this.parseDataUrlToBytes(data),
		);
		const collectors: SlideShapeCollectors = {
			shapes: [],
			pics: [],
			connectors: [],
			graphicFrames: [],
			groups: [],
			model3ds: [],
			contentParts: [],
			zooms: [],
		};

		const ctx: SaveSlideContext = {
			connectorShapeIds: nativeShapeIds,
			slide,
			slideRelationships,
			slideRelationshipRegistry,
			resolveHyperlinkRelationshipId: (target: string, forceExternal?: boolean) =>
				slideRelationshipRegistry.resolveHyperlinkRelationshipId(target, forceExternal),
			getSlideRelationshipMap: () => slideRelationshipRegistry.toRelationshipMap(),
			slideTargetAt: (index: number) => {
				const target = slidePaths[index];
				return target ? relativePartTarget(slide.id, target) : undefined;
			},
			resolvedMediaBytes,
			saveSession,
			slideImageRelationshipType: constants.slideImageRelationshipType,
			slideMediaRelationshipType: constants.slideMediaRelationshipType,
			slideVideoRelationshipType: constants.slideVideoRelationshipType,
			slideAudioRelationshipType: constants.slideAudioRelationshipType,
		};

		// `p:spTree` is an ordered sequence and document order IS paint order, but
		// the collectors below are one array per tag. Stamp each emitted node with
		// the position of the element that produced it so the interleaved order
		// can be restored just before serialization.
		const childOrder = new SpTreeChildOrderTracker(collectors);
		const inherited = new Map<string, InheritedPartContext>();
		for (const el of slide.elements) {
			this.processSlideElement(
				el,
				collectors,
				(await this.inheritedContextFor(el, ctx, inherited, slidePaths, constants)) ?? ctx,
			);
			childOrder.capture();
		}
		this.writeInheritedRelationships(inherited);

		const alternateContentByIdentity = collectAlternateContentByIdentity(
			spTree,
			this.alternateContentBlockByRawXml,
		);

		// Assign lists back to spTree
		spTree['p:sp'] = collectors.shapes;
		spTree['p:pic'] = collectors.pics;
		spTree['p:cxnSp'] = collectors.connectors;
		spTree['p:graphicFrame'] = collectors.graphicFrames;
		if (collectors.groups.length > 0) {
			spTree['p:grpSp'] = collectors.groups;
		} else {
			delete spTree['p:grpSp'];
		}
		if (collectors.model3ds.length > 0) {
			spTree['p16:model3D'] = collectors.model3ds;
		} else {
			delete spTree['p16:model3D'];
		}
		// `<p:contentPart>` is a direct child of `<p:spTree>` per CT_GroupShape
		// (§19.3.1.42). Stream B Phase 3 routes parsed contentPart elements
		// through their own collector so they no longer end up inside `<p:sp>`.
		if (collectors.contentParts.length > 0) {
			spTree['p:contentPart'] = collectors.contentParts;
		} else {
			delete spTree['p:contentPart'];
		}
		if (collectors.zooms.length > 0) {
			spTree['pslz:sldZm'] = collectors.zooms.filter((zoom) => zoom['pslz:sldZmObj']);
			spTree['psezm:sectionZm'] = collectors.zooms.filter((zoom) => zoom['psezm:sectionZmObj']);
			spTree['psuz:summaryZm'] = collectors.zooms.filter((zoom) => zoom['psuz:summaryZmObj']);
		} else {
			delete spTree['pslz:sldZm'];
			delete spTree['psezm:sectionZm'];
			delete spTree['psuz:summaryZm'];
		}

		// Re-wrap `<mc:AlternateContent>` envelopes (CC-4).  Parse merged
		// the selected branch's children into the spTree's flat type-arrays;
		// here we lift them back out into their original AC envelope so
		// legacy renderers (older Office, LibreOffice) keep their fallback.
		this.reapplyAlternateContentEnvelopes(spTree, collectors, alternateContentByIdentity);
		this.wrapNewContentPartEnvelopes(spTree, collectors.contentParts);
		this.wrapNewModel3DEnvelopes(spTree, collectors.graphicFrames);
		this.wrapNewZoomEnvelopes(spTree, collectors.zooms);

		// The loaded timing may still name shapes that were deleted, or paragraphs of text that is
		// a graphic now.
		const { all: shapeIds, textless } = shapeTreeIds(spTree);
		const removed = new Set([...knownShapeIds].filter((id) => !shapeIds.has(id)));
		const { timing: prunedTiming, untriggered } = timingToWrite
			? pruneRawTiming(timingToWrite, { removed, textless })
			: { timing: undefined, untriggered: 0 };
		triggersLost += untriggered;
		if (triggersLost > 0 && triggersLost !== this.reportedLostTriggers.get(slide.id)) {
			this.unreadLostTriggers.set(slide.id, triggersLost);
		} else {
			this.unreadLostTriggers.delete(slide.id);
			if (triggersLost === 0) this.reportedLostTriggers.delete(slide.id);
		}
		if (timingToWrite && slide.animations?.some((animation) => animation.nativePaintTemplate)) {
			// The tree owns the painted behaviours and their new ids from here on. The slide gets it
			// whole: only the file leaves out what the deleted shapes had.
			slide.rawTiming = timingToWrite;
			for (const animation of slide.animations) delete animation.nativePaintTemplate;
		}
		if (prunedTiming !== timingToWrite) {
			reconcileSlideTiming({
				slideNode,
				timingNode: prunedTiming,
				sourceNode: timingToWrite,
				getLocalName: (key) => this.compatibilityService.getXmlLocalName(key),
			});
			// The slide keeps the tree it has: in a room the next edit would share the pruned one, and
			// the effects would be gone when somebody undoes the deletion.
		}

		// Validate and deduplicate shape IDs to prevent MS Office corruption. The
		// whole part is the reference root so `p:timing` targets and the
		// `pptx:animation` extension follow a renumbered shape; the map is then
		// replayed onto the live model (elements, `rawTiming`, ActiveX controls,
		// the last of which is serialized from the typed model further below).
		const { reassigned, ids: reassignedIds } = shapeIdValidator.repairShapeIds(
			spTree,
			(v) => this.ensureArray(v),
			xmlObj,
			reservedShapeId,
		);
		if (reassigned > 0) {
			applyShapeIdMapToSlide(slide, reassignedIds);
			this.compatibilityService.reportWarning({
				code: 'SHAPE_ID_DEDUPLICATED',
				severity: 'info',
				message: `Reassigned ${reassigned} duplicate shape ID(s) on slide '${slide.id}'.`,
				scope: 'save',
				slideId: slide.id,
			});
		}

		slideRelsRoot['Relationship'] = slideRelationships;
		slideRelsData['Relationships'] = slideRelsRoot;
		this.zip.file(slideRelsPath, this.builder.build(slideRelsData));

		this.applySlideDrawingGuides(slideNode, slide);
		this.deduplicateExtensionLists(xmlObj);

		// PK-H2: hoist `xmlns:a16` from leaf elements to the slide root and
		// extend `mc:Ignorable` to include `a16`. This keeps Office's
		// "Repair" dialog quiet on round-trip and matches what PowerPoint's
		// own writer emits.
		if (slideContainsA16Element(slideNode)) {
			ensureA16NamespaceOnSlideRoot(slideNode);
		}
		if (slideContainsMathElement(slideNode)) {
			ensureMathNamespaceOnSlideRoot(slideNode);
		}

		// Rebuild `<p:controls>` from the typed ActiveX model so control edits
		// (rename, spid retarget, add/remove) round-trip. Undefined means the
		// slide was never parsed for controls, so leave any raw passthrough
		// intact rather than wiping it.
		if (slide.activeXControls !== undefined) {
			applyActiveXControlsToSlide(xmlObj, slide.activeXControls);
		}

		// Serialize through an order-corrected shallow clone: the shape tree is
		// re-interleaved into `slide.elements` order and the slide root is put
		// back into `CT_Slide` sequence. The clone keeps the marker keys out of
		// the cached slide map, so the next save still sees plain tag arrays.
		this.zip.file(
			slide.id,
			this.builder.build(
				buildOrderedSlideXml({
					xmlObj,
					positionOf: (node) => childOrder.positionOf(node),
					getLocalName: (key) => this.compatibilityService.getXmlLocalName(key),
				}),
			),
		);
		// The archive now holds THIS model. Fingerprinting here rather than at
		// the end of `save()` keeps the baseline pinned to the state that
		// actually produced the bytes: anything mutated afterwards is a genuine
		// difference and must be rewritten on the next save.
		this.savedSlideFingerprints.set(slide.id, fingerprintSlide(slide));
	}

	/**
	 * Where an inherited shape that this save writes puts its relationships: on the layout or master
	 * its markup goes to. Undefined for the slide's own shapes and for inherited ones left alone.
	 */
	private async inheritedContextFor(
		el: PptxElement,
		slide: SaveSlideContext,
		contexts: Map<string, InheritedPartContext>,
		slidePaths: readonly string[],
		constants: PptxSaveConstants,
	): Promise<SaveSlideContext | undefined> {
		if (!this.isTemplateElementId(el.id) || !this.templateElementBaselines.willWrite(el)) return;
		const part = this.inheritedPartOf(slide.slide, el.id);
		if (!part) return;
		let inherited = contexts.get(part);
		if (!inherited) {
			inherited = await inheritedPartContext({
				part,
				slide,
				slidePaths,
				readXml: (path) => this.readPartXml(path),
				buildXml: (xml) => this.builder.build(xml),
				relationshipsNamespace: constants.relationshipsNamespace,
			});
			contexts.set(part, inherited);
			const markup = await this.zip.file(part)?.async('string');
			noteShownPictures(this.shownPictures, part, markup, inherited.context.slideRelationships);
			// The part can have been given relationships since it was loaded.
			this.slideRelsMap.set(part, inherited.context.getSlideRelationshipMap());
		}
		return inherited.context;
	}

	private writeInheritedRelationships(contexts: ReadonlyMap<string, InheritedPartContext>): void {
		for (const [part, { context, changedRelationships }] of contexts) {
			const xml = changedRelationships();
			if (xml === undefined) continue;
			this.zip.file(relationshipsPartFor(part), xml);
			this.slideRelsMap.set(part, context.getSlideRelationshipMap());
		}
	}

	/**
	 * Largest `p:cNvPr/@id` already present anywhere in a shape tree, including
	 * the implicit `<p:spTree>` group's own reserved id. Used to seed minting of
	 * fresh animation-target shape ids so they never collide with a reserved id.
	 */
	protected maxCnvPrId(spTree: XmlObject): number {
		let max = 0;
		const nvContainers = [
			'p:nvSpPr',
			'p:nvPicPr',
			'p:nvCxnSpPr',
			'p:nvGraphicFramePr',
			'p:nvGrpSpPr',
		];
		const visit = (node: XmlObject): void => {
			for (const nvKey of nvContainers) {
				const nv = node[nvKey] as XmlObject | undefined;
				const cNvPr = nv?.['p:cNvPr'] as XmlObject | undefined;
				if (cNvPr?.['@_id'] !== undefined) {
					const n = Number.parseInt(String(cNvPr['@_id']), 10);
					if (Number.isFinite(n) && n > max) {
						max = n;
					}
				}
			}
			for (const listKey of ['p:sp', 'p:pic', 'p:cxnSp', 'p:graphicFrame', 'p:grpSp']) {
				for (const child of this.ensureArray(node[listKey]) as XmlObject[]) {
					visit(child);
				}
			}
		};
		visit(spTree);
		return max;
	}

	/**
	 * Re-wrap selected children with their original `<mc:AlternateContent>`
	 * envelope (CC-4).
	 *
	 * Parsing merged the selected branch (Choice when supported, otherwise
	 * Fallback) into the spTree's tag arrays.  Without re-wrapping, dirty
	 * save would emit flat `<p:sp>`/`<p:pic>` etc. and drop the
	 * `<mc:Fallback>` branch — losing legacy rendering for files originally
	 * authored with newer-namespace features.
	 *
	 * Strategy: for each XmlObject in `collectors.*` that traces back to a
	 * known AC block, group by block and:
	 *   1. Remove the node from its flat collector / spTree array.
	 *   2. Clone the original AC envelope.
	 *   3. Replace the selected branch's `<{tag}>` children with the
	 *      live (possibly edited) nodes from the collectors.
	 *   4. Leave the unselected branch verbatim.
	 *
	 * Final envelopes are appended to `spTree['mc:AlternateContent']`.
	 */
	protected reapplyAlternateContentEnvelopes(
		spTree: XmlObject,
		collectors: SlideShapeCollectors,
		alternateContentByIdentity?: ReadonlyMap<string, AlternateContentBlock | undefined>,
	): void {
		const TAG_TO_COLLECTOR: Record<string, XmlObject[] | undefined> = {
			'p:sp': collectors.shapes as XmlObject[],
			'p:pic': collectors.pics as XmlObject[],
			'p:cxnSp': collectors.connectors as XmlObject[],
			'p:graphicFrame': collectors.graphicFrames as XmlObject[],
			'p:grpSp': collectors.groups as XmlObject[],
			'p:contentPart': collectors.contentParts as XmlObject[],
			// `model3d` does not flow through SHAPE_TREE_ELEMENT_TAGS, but the
			// AC pathway in OpenXML decks frequently uses Choice = p16:model3D
			// + Fallback = p:pic, so map it for completeness.
			'p16:model3D': collectors.model3ds as XmlObject[],
		};

		// Walk every collected node and find which ones are AC-backed.  Group
		// by block reference so a multi-element AC envelope is rebuilt once.
		const blockGroups = new Map<
			AlternateContentBlock,
			Array<{ tag: string; node: XmlObject; collector: XmlObject[] }>
		>();
		for (const tag of Object.keys(TAG_TO_COLLECTOR)) {
			const collector = TAG_TO_COLLECTOR[tag];
			if (!collector) {
				continue;
			}
			for (const node of collector) {
				const block = resolveAlternateContentBlock(
					tag,
					node,
					this.alternateContentBlockByRawXml,
					alternateContentByIdentity,
				);
				if (!block) {
					continue;
				}
				let entries = blockGroups.get(block);
				if (!entries) {
					entries = [];
					blockGroups.set(block, entries);
				}
				entries.push({ tag, node, collector });
			}
		}
		for (const node of collectors.zooms) {
			const tag = node['psuz:summaryZmObj']
				? 'psuz:summaryZm'
				: node['psezm:sectionZmObj']
					? 'psezm:sectionZm'
					: 'pslz:sldZm';
			const block = resolveAlternateContentBlock(
				tag,
				node,
				this.alternateContentBlockByRawXml,
				alternateContentByIdentity,
			);
			if (!block) {
				continue;
			}
			let entries = blockGroups.get(block);
			if (!entries) {
				entries = [];
				blockGroups.set(block, entries);
			}
			entries.push({ tag, node, collector: collectors.zooms as XmlObject[] });
		}

		if (blockGroups.size === 0) {
			return;
		}

		const envelopes: XmlObject[] = [];

		for (const [block, entries] of blockGroups) {
			// Pull the live nodes out of the flat tag arrays so they aren't
			// double-emitted (once at the top of spTree, once inside the AC).
			for (const entry of entries) {
				const idx = entry.collector.indexOf(entry.node);
				if (idx !== -1) {
					entry.collector.splice(idx, 1);
				}
			}

			// Clone the original AC envelope (shallow per branch — we don't
			// touch the Fallback's internals).
			const clonedAc: XmlObject = { ...block.rawAc };

			// Group live entries by tag for branch reassembly.
			const liveByTag = new Map<string, XmlObject[]>();
			for (const entry of entries) {
				let arr = liveByTag.get(entry.tag);
				if (!arr) {
					arr = [];
					liveByTag.set(entry.tag, arr);
				}
				arr.push(entry.node);
			}

			if (block.selectedBranch === 'choice') {
				const choices = [...this.ensureArray(clonedAc['mc:Choice'])] as XmlObject[];
				const targetIdx = block.choiceIndex ?? 0;
				const original = choices[targetIdx];
				if (original) {
					const rebuilt: XmlObject = { ...original };
					// Strip every shape-tree tag from the original branch — we
					// replace them entirely with the live nodes (which carry
					// any user edits).  Non-element keys (`@_Requires`,
					// extension lists, etc.) are preserved.
					for (const tag of SHAPE_TREE_ELEMENT_TAGS) {
						delete rebuilt[tag];
					}
					for (const [tag, nodes] of liveByTag) {
						rebuilt[tag] = nodes.length === 1 ? nodes[0] : nodes;
					}
					choices[targetIdx] = rebuilt;
					clonedAc['mc:Choice'] = choices.length === 1 ? choices[0] : choices;
				}
			} else {
				// Fallback was the rendered branch — rebuild it analogously.
				const fallback = clonedAc['mc:Fallback'] as XmlObject | undefined;
				if (fallback) {
					const rebuilt: XmlObject = { ...fallback };
					for (const tag of SHAPE_TREE_ELEMENT_TAGS) {
						delete rebuilt[tag];
					}
					for (const [tag, nodes] of liveByTag) {
						rebuilt[tag] = nodes.length === 1 ? nodes[0] : nodes;
					}
					clonedAc['mc:Fallback'] = rebuilt;
				}
			}

			envelopes.push(clonedAc);
		}

		// Re-publish the now-trimmed collectors back onto the spTree.
		spTree['p:sp'] = collectors.shapes;
		spTree['p:pic'] = collectors.pics;
		spTree['p:cxnSp'] = collectors.connectors;
		spTree['p:graphicFrame'] = collectors.graphicFrames;
		if (collectors.groups.length > 0) {
			spTree['p:grpSp'] = collectors.groups;
		} else {
			delete spTree['p:grpSp'];
		}
		if (collectors.contentParts.length > 0) {
			spTree['p:contentPart'] = collectors.contentParts;
		} else {
			delete spTree['p:contentPart'];
		}
		if (collectors.model3ds.length > 0) {
			spTree['p16:model3D'] = collectors.model3ds;
		} else {
			delete spTree['p16:model3D'];
		}
		if (collectors.zooms.length > 0) {
			spTree['pslz:sldZm'] = collectors.zooms.filter((zoom) => zoom['pslz:sldZmObj']);
			spTree['psezm:sectionZm'] = collectors.zooms.filter((zoom) => zoom['psezm:sectionZmObj']);
			spTree['psuz:summaryZm'] = collectors.zooms.filter((zoom) => zoom['psuz:summaryZmObj']);
		} else {
			delete spTree['pslz:sldZm'];
			delete spTree['psezm:sectionZm'];
			delete spTree['psuz:summaryZm'];
		}

		// Append the rebuilt envelopes.
		spTree['mc:AlternateContent'] = envelopes.length === 1 ? envelopes[0] : envelopes;
	}

	/**
	 * Warn about effects that lost their trigger, once per slide: the slide keeps its triggers, so
	 * every later save finds the same ones missing. Every save repeats what nobody has read yet,
	 * also when it did not write that slide again.
	 */
	protected reportLostTriggers(slides: readonly PptxSlide[]): void {
		for (const { id } of slides) {
			if (!this.unreadLostTriggers.has(id)) continue;
			this.compatibilityService.reportWarning({
				code: 'SAVE_ANIMATION_TRIGGER_REMOVED',
				message:
					'An animation was started by a shape or bookmark that is no longer on the slide. It now starts on a click.',
				scope: 'save',
				slideId: id,
			});
		}
	}
}
