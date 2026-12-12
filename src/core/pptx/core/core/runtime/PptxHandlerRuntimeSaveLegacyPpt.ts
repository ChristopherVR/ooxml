import type { PptxMasterTextStyles, PptxSlide } from '../../types';
import type { PptxHandlerSaveOptions } from '../types';
import { estimateWavDurationMs } from '../../utils/media-duration-wav';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveHandoutInfrastructure';

/** Serialises the deck being saved as a Transitional `.pptx` (see `saveAsLegacyPpt`). */
export type LegacyPptxSerializer = () => Promise<Uint8Array>;

/** Limit the extra PCM kept while the binary writer assembles one presentation. */
const MAX_CONVERTED_AUDIO_BYTES = 64 * 1024 * 1024;

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/** Collect embedded audio for the binary writer. Leave linked media alone. */
	private async resolveAudioMediaBytes(
		slides: PptxSlide[],
		convert: PptxHandlerSaveOptions['pptAudioToWav'],
	): Promise<Map<string, Uint8Array>> {
		const paths = new Map<string, () => Promise<Uint8Array | undefined>>();
		const walk = (elements: PptxSlide['elements']): void => {
			for (const el of elements) {
				if (el.type === 'group') walk(el.children);
				if (el.type !== 'media' || el.mediaType !== 'audio' || el.isLinked) continue;
				const { mediaData, mediaPath } = el;
				if (mediaPath && this.zip.file(mediaPath)) {
					paths.set(mediaPath, async () => this.zip.file(mediaPath)?.async('uint8array'));
				} else if (mediaData?.startsWith('data:audio/')) {
					paths.set(mediaData, async () => this.parseDataUrlToBytes(mediaData)?.bytes);
				}
			}
		};
		for (const slide of slides) walk(slide.elements);
		const resolved = new Map<string, Uint8Array>();
		let remaining = MAX_CONVERTED_AUDIO_BYTES;
		// Decode one clip at a time. A failed decode follows convertMedia's normal warning path.
		for (const [key, read] of paths) {
			const bytes = await read();
			if (!bytes?.length) continue;
			if (estimateWavDurationMs(bytes)) {
				resolved.set(key, bytes);
				continue;
			}
			if (!convert || remaining <= 44) continue;
			const wav = await convert(bytes, remaining).catch(() => undefined);
			if (!wav || wav.length > remaining || !estimateWavDurationMs(wav)) continue;
			remaining -= wav.length;
			resolved.set(key, wav);
		}
		return resolved;
	}

	/**
	 * The text styles of the master at `masterPath` (the first slide's master
	 * when omitted), preferring an edited copy passed in `options.slideMasters`
	 * over the styles parsed at load.
	 */
	private legacyMasterTextStyles(
		slides: PptxSlide[],
		options: PptxHandlerSaveOptions | undefined,
		masterPath?: string,
	): PptxMasterTextStyles | undefined {
		const layoutPath = slides[0]?.layoutPath;
		const path =
			(masterPath && this.masterTxStylesCache.has(masterPath) ? masterPath : undefined) ??
			(layoutPath ? this.resolveMasterPathForLayout(layoutPath) : undefined) ??
			this.masterTxStylesCache.keys().next().value;
		if (!path) {
			return undefined;
		}
		const edited = options?.slideMasters?.find((master) => master.path === path)?.txStyles;
		return edited ?? this.masterTxStylesCache.get(path);
	}

	/**
	 * Serialise `slides` to a legacy binary PowerPoint 97-2003 (`.ppt`) file.
	 *
	 * @param slides - The (possibly mutated) live slide array.
	 * @param options - `pptPassword` and `rasterizeSvg` (the `.ppt`-only
	 *   options), `customShows` and `slideMasters`; every OOXML-specific
	 *   option (conformance, embedded fonts, table styles, ...) has no binary
	 *   `.ppt` counterpart and is ignored.
	 * @param saveAsPptx - Serialises the same slides as a Transitional `.pptx`
	 *   (the save pipeline's own OOXML path), the source of the `metroBlob`
	 *   packages and of the master's placeholders and theme round-trip atoms;
	 *   omit to write plain fallbacks and a default master only.
	 */
	protected async saveAsLegacyPpt(
		slides: PptxSlide[],
		options: PptxHandlerSaveOptions | undefined,
		saveAsPptx?: LegacyPptxSerializer,
	): Promise<Uint8Array> {
		const {
			buildDeckMasterRoundTripsFromPptx,
			buildMetroBlobs,
			buildPptFile,
			convertDeckToWriteModel,
			deckNeedsMetroBlobs,
			convertMasterTextStyles,
			resolvePictureSources,
		} = await import('../../ppt/writer');
		// One Transitional .pptx save feeds both the metroBlob packages and each
		// main master's placeholders, theme and text-style round-trip atoms.
		const pptxBytes = saveAsPptx ? await saveAsPptx() : undefined;
		const metroBlobs =
			pptxBytes && deckNeedsMetroBlobs(slides)
				? await buildMetroBlobs(pptxBytes, slides)
				: undefined;
		const deckMasters = pptxBytes ? await buildDeckMasterRoundTripsFromPptx(pptxBytes) : undefined;
		this.compatibilityService.resetWarnings();
		if (this.vbaProjectBin || options?.vbaProject) {
			this.compatibilityService.reportWarning({
				code: 'PPT_EXPORT_WITHOUT_VBA',
				severity: 'warning',
				scope: 'save',
				message: 'The PowerPoint 97-2003 copy excludes VBA. Keep the macro-enabled original.',
			});
		}
		const resolvedMedia = await this.resolveAudioMediaBytes(slides, options?.pptAudioToWav);
		const resolvedPictures = await resolvePictureSources(
			slides,
			async (path) => this.zip.file(path)?.async('uint8array'),
			{ rasterizeSvg: options?.rasterizeSvg },
		);
		const deck = convertDeckToWriteModel(
			slides,
			this.rawSlideWidthEmu || 9144000,
			this.rawSlideHeightEmu || 6858000,
			(warning) => this.compatibilityService.reportWarning(warning),
			options?.customShows,
			resolvedMedia,
			metroBlobs,
			resolvedPictures,
		);
		if (deckMasters && deckMasters.masterPaths.length > 1) {
			// One .ppt main master per source master a slide uses, each slide
			// pointing at its own (see `buildDeckMasterRoundTripsFromPptx`).
			deck.masters = deckMasters.masters.map((roundTrip, i) => {
				const styles = convertMasterTextStyles(
					this.legacyMasterTextStyles(slides, options, deckMasters.masterPaths[i]),
					roundTrip.themeFonts,
				);
				return styles ? { roundTrip, styles } : { roundTrip };
			});
			deck.slides.forEach((slide, i) => {
				const masterIndex = deckMasters.slideMasterIndex[i];
				if (masterIndex !== undefined) slide.masterIndex = masterIndex;
			});
		} else {
			const master = deckMasters?.masters[0];
			const masterStyles = convertMasterTextStyles(
				this.legacyMasterTextStyles(slides, options, deckMasters?.masterPaths[0]),
				master?.themeFonts,
			);
			if (masterStyles) deck.masterStyles = masterStyles;
			if (master) deck.master = master;
		}
		return buildPptFile(deck, {
			...(options?.pptPassword !== undefined && { password: options?.pptPassword }),
		});
	}
}
