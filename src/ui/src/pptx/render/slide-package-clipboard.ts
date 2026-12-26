import type {
	ParsedTableStyleMap,
	PptxData,
	PptxElement,
	PptxEmbeddedFont,
	PptxHandler as Handler,
	PptxSlide,
} from 'ooxml-core/pptx';
import {
	PptxHandler,
	createSlideClipboardPackage,
	SLIDE_PACKAGE_CLIPBOARD_MIME,
	importSlidePackage,
	serializeSlidePackageClipboard,
} from 'ooxml-core/pptx';
import { cloneSlide } from './clone';
import { prepareSlidesForHostMedia } from 'ooxml-core/pptx/editor/render/collaboration-sync';
import { readHostSlidesForSave } from './collaboration-slide-publisher';
import {
	HOST_MEDIA_LOADED_ORIGIN,
	observeYDocSlides,
	readSlidesFromYDoc,
	type YDocLike,
} from './collaboration-sync';
import { clipboardTextFormats, writeClipboardFormats } from './clipboard-text-formats';
import { recoverySnapshotIntent, saveDeckWithPassword } from './deck-save-encryption';
import { presentationCopies, presentationProjects } from './vba-save';
import { clearInPageSlidePackage, storeInPageSlidePackage } from './slide-package-page-store';
import { mergeRoomSlideImport } from './slide-package-room-import';
import type { ReuseSlidesOptions } from './ribbon-insert-state';
import { readSlidePackage, writeSystemPreview } from './slide-package-transport';
import { presentationClipboardPreview } from 'ooxml-core/pptx/ui';
import type { CompatibilityWarningToast } from './compatibility-warning-toasts';
import { fontsLeftOutToast, IMPORT_NOT_SHARED_TOAST } from './slide-import-notice';
import type { TableStyleSaveOptions } from './table-style-map-edits';
import { buildSaveSlides, partitionTemplateElements } from './template-editing';
import {
	collectMediaElements,
	resolveMediaElementSource,
	resolveTableCellImageUrls,
	resolveTableStyleImageUrls,
	resolveTextFillBlipUrls,
} from '../loader';

export interface SlidePackageClipboardSnapshot {
	handler: Handler;
	slides: readonly PptxSlide[];
	templateElementsBySlideId: Readonly<Record<string, readonly PptxElement[]>>;
	allowExternalImages?: boolean;
	editable?: boolean;
	/** The table styles as they are now: edits of them are part of what is copied and pasted into. */
	tableStyles?: TableStyleSaveOptions;
}
export interface SlidePackageClipboardPaste {
	handler: Handler;
	data: PptxData;
	slides: PptxSlide[];
	templateElementsBySlideId: Record<string, PptxElement[]>;
	mediaUrls: Map<string, string>;
	insertAt: number;
	count: number;
	/** The table styles to show and save from now on; absent when the slides brought none. */
	tableStyles?: { tableStyleMap: ParsedTableStyleMap; tableStylesToDelete: string[] };
	/** The embedded fonts from now on; absent when the slides brought none. */
	embeddedFonts?: PptxEmbeddedFont[];
}
export interface SlidePackageClipboardHost {
	getSnapshot(): SlidePackageClipboardSnapshot | null;
	/** @internal The binding's attached room, if any, for exact package serialization. */
	getCollaborationDoc?(): YDocLike | null | undefined;
	/**
	 * A PNG of the first copied slide, offered to other applications beside the package (as
	 * PowerPoint does). Optional; a failed or missing picture never fails the copy.
	 */
	renderSlidePng?(index: number): Promise<Blob | null>;
	/** Adopt the handler/model through the binding's single history transaction. */
	commit(result: SlidePackageClipboardPaste): void;
	/** Tell the user what of the slides could not be copied or pasted. */
	notify?(toast: CompatibilityWarningToast): void;
}

/** Browser transport and resource ownership; all package operations remain in core. */
export function createSlidePackageClipboard(initialHost: SlidePackageClipboardHost) {
	let host = initialHost,
		disposed = false,
		pending = false;
	const retiredHandlers = new Set<Handler>();
	const mediaUrls = new Set<string>();
	const snapshot = () => {
		if (disposed) throw new Error('Presentation is closed');
		if (pending) throw new Error('Another clipboard operation is in progress');
		const value = host.getSnapshot();
		if (!value) throw new Error('Open a presentation first');
		return value;
	};
	const alignedRoomSlides = (before: SlidePackageClipboardSnapshot, doc?: YDocLike | null) => {
		const room = readHostSlidesForSave(doc);
		// The command's indices refer to the displayed order, not an unseen room revision.
		if (
			room &&
			(room.length !== before.slides.length ||
				room.some((slide, i) => slide.id !== before.slides[i]?.id))
		) {
			throw new Error('Presentation changed. Try again');
		}
		return room;
	};
	async function importSlides(
		insertAt: number,
		getSource: () => Promise<ArrayBuffer | Uint8Array>,
		slideIndices?: readonly number[],
		useDestinationTheme = false,
	): Promise<void> {
		const before = snapshot();
		if (before.editable === false) throw new Error('Presentation is read-only');
		const doc = host.getCollaborationDoc?.();
		const roomSlides = alignedRoomSlides(before, doc);
		const roomSnapshot = roomSlides && JSON.stringify(roomSlides);
		const destinationSlides = doc && roomSlides ? readSlidesFromYDoc(doc) : undefined;
		const project = presentationProjects.get(before.handler);
		const revision = project?.revision;
		let roomChanged = false;
		const unobserveRoom =
			doc && roomSlides
				? observeYDocSlides(doc, (_events, transaction) => {
						if (transaction?.origin !== HOST_MEDIA_LOADED_ORIGIN) roomChanged = true;
					})
				: undefined;
		const assertCurrent = () => {
			const current = host.getSnapshot();
			const currentDoc = host.getCollaborationDoc?.();
			if (
				disposed ||
				project !== presentationProjects.get(before.handler) ||
				revision !== project?.revision ||
				current?.editable === false ||
				current?.handler !== before.handler ||
				current?.templateElementsBySlideId !== before.templateElementsBySlideId ||
				current.slides !== before.slides ||
				currentDoc !== doc ||
				roomChanged ||
				roomSnapshot !== JSON.stringify(readHostSlidesForSave(currentDoc))
			)
				throw new Error('Presentation changed while importing slides. Try again');
		};
		pending = true;
		let handler: Handler | undefined,
			committed = false;
		const urls: string[] = [];
		try {
			const source = await getSource();
			assertCurrent();
			const destination = await saveDeckWithPassword(
				before.handler,
				buildSaveSlides(roomSlides ?? before.slides, before.templateElementsBySlideId).map(
					cloneSlide,
				),
				{
					keepUnusedPictures: true,
					...before.tableStyles,
				},
				recoverySnapshotIntent(),
			);
			if (
				roomSlides &&
				before.handler
					.getCompatibilityWarnings()
					.some(({ code }) => code === 'SAVE_ELEMENT_SKIPPED')
			) {
				throw new Error('Cannot import slides without preserving the destination presentation');
			}
			const imported = await importSlidePackage(destination, source, {
				insertAt,
				...(slideIndices ? { slideIndices } : {}),
				useDestinationTheme,
				...(destinationSlides && { reservedSlidePaths: destinationSlides.map(({ id }) => id) }),
			});
			handler = new PptxHandler();
			const data = await handler.load(
				imported.bytes.buffer.slice(
					imported.bytes.byteOffset,
					imported.bytes.byteOffset + imported.bytes.byteLength,
				) as ArrayBuffer,
				{
					eagerDecodeImages: true,
					allowExternalImages: before.allowExternalImages ?? false,
					recoveryCopy: presentationCopies.has(destination),
				},
			);
			handler.continueFrom(before.handler);
			data.slides = await resolveTableCellImageUrls(data.slides, (path) =>
				handler!.getImageData(path),
			);
			data.slides = await resolveTextFillBlipUrls(data.slides, (path) =>
				handler!.getImageData(path),
			);
			const importedPaths = new Set(imported.slidePaths);
			const media: import('ooxml-core/pptx').MediaPptxElement[] = [];
			for (const slide of data.slides)
				if (importedPaths.has(slide.id)) collectMediaElements(slide.elements, media);
			const nextMediaUrls = new Map<string, string>();
			for (const element of media) {
				const resolved = await resolveMediaElementSource(element, handler);
				if (resolved.url && resolved.mediaPath) {
					nextMediaUrls.set(resolved.mediaPath, resolved.url);
					if (resolved.isBlobUrl) urls.push(resolved.url);
				} else element.mediaMissing = true;
			}
			const styles =
				imported.added.tableStyles &&
				(await resolveTableStyleImageUrls(data.tableStyleMap, (path) =>
					handler!.getImageData(path),
				));
			assertCurrent();
			const at = Math.min(Math.max(0, insertAt), (roomSlides ?? before.slides).length);
			const partition = partitionTemplateElements(
				destinationSlides ? data.slides.filter(({ id }) => importedPaths.has(id)) : data.slides,
			);
			const next =
				doc && destinationSlides
					? mergeRoomSlideImport(
							destinationSlides,
							before.templateElementsBySlideId,
							partition,
							imported.slidePaths,
							at,
						)
					: partition;
			if (doc && destinationSlides) {
				// A failed upload must not adopt a new handler or a locally changed deck.
				await prepareSlidesForHostMedia(next.slides, doc);
				assertCurrent();
			}
			// Only a replacement built from the live destination may inherit its
			// project session. The copied slides never supply the VBA project.
			if (project) presentationProjects.set(handler, project);
			host.commit({
				handler,
				data,
				...next,
				mediaUrls: nextMediaUrls,
				insertAt: at,
				count: imported.slidePaths.length,
				...(styles && {
					tableStyles: {
						// Those of the deck stay as they are, with the pictures that they show.
						tableStyleMap: { ...styles, ...before.tableStyles?.tableStyles },
						tableStylesToDelete: (before.tableStyles?.tableStylesToDelete ?? []).filter(
							(id) => !(id in styles),
						),
					},
				}),
				...(imported.added.fonts && { embeddedFonts: data.embeddedFonts ?? [] }),
			});
			retiredHandlers.add(before.handler);
			for (const url of urls) mediaUrls.add(url);
			committed = true;
			const { leftOut, added } = imported;
			for (const toast of [
				fontsLeftOutToast(leftOut),
				doc && destinationSlides && (added.tableStyles || added.fonts)
					? IMPORT_NOT_SHARED_TOAST
					: undefined,
			])
				if (toast) host.notify?.(toast);
		} finally {
			unobserveRoom?.();
			pending = false;
			if (!committed) {
				if (handler) presentationProjects.delete(handler);
				handler?.dispose();
				for (const url of urls) URL.revokeObjectURL(url);
			}
		}
	}

	return {
		updateHost(next: SlidePackageClipboardHost): void {
			host = next;
		},
		async copy(indexes: readonly number[]): Promise<void> {
			const before = snapshot();
			if (!indexes.length) throw new Error('Select slides to copy');
			const clipboard = globalThis.navigator?.clipboard;
			const slides = buildSaveSlides(
				alignedRoomSlides(before, host.getCollaborationDoc?.()) ?? before.slides,
				before.templateElementsBySlideId,
			).map(cloneSlide);
			pending = true;
			try {
				const text = before.handler
					.save(slides, before.tableStyles)
					.then((bytes) =>
						createSlideClipboardPackage(bytes, indexes, (leftOut) => {
							const toast = fontsLeftOutToast(leftOut);
							if (toast) host.notify?.(toast);
						}),
					)
					.then(serializeSlidePackageClipboard);
				const preview = indexes
					.map((index) => presentationClipboardPreview(slides[index]?.elements ?? []))
					.join('\n\n');
				const canWriteItems = typeof ClipboardItem !== 'undefined' && !!clipboard?.write;
				const rich =
					canWriteItems && preview
						? clipboardTextFormats(
								ClipboardItem,
								indexes.map((i) => slides[i]?.elements ?? []),
							)
						: {};
				const first = indexes[0]!;
				const render = host.renderSlidePng?.bind(host);
				const picture =
					canWriteItems &&
					(ClipboardItem.supports?.('image/png') ?? true) &&
					(render ||
						(typeof Image !== 'undefined' && typeof before.handler.exportSlides === 'function'))
						? (async () => {
								const png = render
									? await render(first)
									: await (
											await import('../export/slide-clipboard-picture')
										).slideClipboardPicture(before.handler, slides, first);
								if (!png) throw new Error('No slide picture');
								return png;
							})()
						: undefined;
				picture?.catch(() => undefined);
				if (!canWriteItems || ClipboardItem.supports?.(SLIDE_PACKAGE_CLIPBOARD_MIME) !== true) {
					// Safari and iPadOS have no custom clipboard formats: keep the package in the page so
					// slides still paste between decks here, and give other applications the text and
					// picture. The system write starts synchronously, inside the user's gesture.
					const system = writeSystemPreview(clipboard, canWriteItems, preview, picture, rich);
					storeInPageSlidePackage({ text: await text, preview });
					await system;
					return;
				}
				const blob = text.then(
					(value) => new Blob([value], { type: SLIDE_PACKAGE_CLIPBOARD_MIME.slice(4) }),
				);
				const formats: Record<string, Blob | Promise<Blob>> = {
					[SLIDE_PACKAGE_CLIPBOARD_MIME]: blob,
					'text/plain': new Blob([preview], { type: 'text/plain' }),
				};
				blob.catch(() => undefined);
				const write = writeClipboardFormats(
					(data) => clipboard!.write([new ClipboardItem(data)]),
					formats,
					rich,
					picture,
				);
				const settled = await Promise.allSettled([write, text]);
				if (settled[1]?.status === 'rejected') throw settled[1].reason;
				if (settled[0]?.status === 'rejected') throw settled[0].reason;
				storeInPageSlidePackage({ text: await text, preview });
			} catch (error) {
				clearInPageSlidePackage();
				throw error;
			} finally {
				pending = false;
			}
		},
		paste(insertAt: number): Promise<void> {
			return importSlides(insertAt, () => readSlidePackage(globalThis.navigator?.clipboard));
		},
		importSlides(
			insertAt: number,
			source: ArrayBuffer,
			slideIndices: readonly number[],
			options: ReuseSlidesOptions,
		): Promise<void> {
			return importSlides(
				insertAt,
				() => Promise.resolve(source),
				slideIndices,
				options.useDestinationTheme,
			);
		},
		dispose(): void {
			disposed = true;
			for (const handler of retiredHandlers) handler.dispose();
			retiredHandlers.clear();
			for (const url of mediaUrls) URL.revokeObjectURL(url);
			mediaUrls.clear();
		},
	};
}
export type SlidePackageClipboard = ReturnType<typeof createSlidePackageClipboard>;
