// Test-only: the smallest binding there can be, on the shared controllers, with a file that others
// can change.
import type { DocumentStorage } from 'ooxml-core/embedding';
import { PptxHandler } from 'ooxml-core/pptx';
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { cloneSlide, cloneTemplateElementsBySlideId } from 'ooxml-core/pptx/editor/render/clone';
import {
	buildSaveSlides,
	partitionTemplateElements,
} from 'ooxml-core/pptx/editor/render/template-editing';

import { sharedFile } from '../../../files/__fixtures__/shared-file';
import { deliverPresentationResult } from '../../export/presentation-save';
import { isRecoveredPresentation } from '../../render/autosave-recovery';
import { createCloudDocumentController, resolveCloudDocumentView } from '../../render/cloud-open';
import { createEditorHistoryController } from '../../render/controller/history-controller';
import {
	createLiveDocumentController,
	type LiveDeckStep,
	type LiveSlideShow,
	type LiveStatus,
	type OpenDeckFields,
} from '../../render/controller/live-document-controller';
import { createSaveProgressController } from '../../render/controller/save-progress-controller';
import { createDeckReplacement } from '../../render/deck-replacement';
import { deckFieldsOf } from '../deck-fields';

export const shapeText = (element: PptxElement | undefined): string | undefined =>
	(element as { text?: string } | undefined)?.text;
export const texts = (slides: readonly PptxSlide[]) =>
	slides.map(({ elements }) => elements.map(shapeText));
export const withText = (element: PptxElement, text: string): PptxElement =>
	({
		...element,
		text,
		textSegments: [{ ...(element as { textSegments?: object[] }).textSegments?.[0], text }],
	}) as PptxElement;

/** Changes a shape by its place on the slide. */
export const edit =
	(slide: number, shape: number, change: (element: PptxElement) => PptxElement) =>
	(slides: PptxSlide[]): PptxSlide[] =>
		slides.map((item, index) =>
			index === slide
				? {
						...item,
						elements: item.elements.map((element, at) => (at === shape ? change(element) : element)),
					}
				: item,
		);
export const write = (slide: number, shape: number, text: string) =>
	edit(slide, shape, (element) => withText(element, text));

export async function readSlides(bytes: Uint8Array): Promise<PptxSlide[]> {
	const { slides } = await new PptxHandler().load(bytes.slice().buffer);
	return partitionTemplateElements(slides).slides;
}

/** The bytes after somebody else changed the presentation. */
export async function remotely(
	bytes: Uint8Array,
	change: (slides: PptxSlide[]) => PptxSlide[],
): Promise<Uint8Array> {
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes.slice().buffer);
	const { slides: own, templateElementsBySlideId } = partitionTemplateElements(slides);
	return handler.save(buildSaveSlides(change(own), templateElementsBySlideId));
}

export interface LiveEditorOptions {
	canEdit?: boolean;
	isLive?: boolean;
	name?: string;
	/** The file is the host's own, given as `storage`, and not one opened from a cloud place. */
	isHosts?: boolean;
}

export async function liveEditor(bytes: Uint8Array, options: LiveEditorOptions = {}) {
	const { canEdit = true, isLive = true, name = 'Deck.pptx', isHosts = false } = options;
	const file = sharedFile(name, 'pptx', bytes, { isLive });
	const root = document.createElement('div');
	root.innerHTML = '<div data-pptx-chrome="ribbon"></div><div data-pptx-chrome="body"></div>';
	document.body.append(root);

	const cloud = createCloudDocumentController();
	const progress = createSaveProgressController();
	const history = createEditorHistoryController<LiveDeckStep>();
	const statuses: LiveStatus[] = [];
	let handler: PptxHandler | null = null;
	let fields = {} as OpenDeckFields;
	let media = new Map<string, string>();
	const state = {
		dirty: false,
		busy: false,
		loading: true,
		shared: false,
		protected: false,
		enabled: true,
		loads: 0,
		installs: 0,
	};
	/** What the host passes. */
	let host: { storage?: DocumentStorage | undefined; fileName?: string | undefined } = isHosts
		? { storage: file.opened.storage, fileName: name }
		: {};
	const view = () => {
		const { file: open, created } = cloud.getSnapshot();
		const { storage, fileName } = host;
		return resolveCloudDocumentView(
			open,
			{ storage, canEdit, fileName, filePath: undefined },
			created,
		);
	};
	const serialize = () =>
		handler!.save(buildSaveSlides(fields.slides, fields.templates as Record<string, PptxElement[]>));
	const saved = () => void (state.dirty = false);

	/** The slide show, by the place of its slide, as the viewers keep it. */
	let show: (Omit<LiveSlideShow, 'slideId'> & { index: number }) | undefined;

	const live = createLiveDocumentController({
		root: () => root,
		handler: () => handler,
		fields: () => fields,
		sources: () => [],
		mediaUrls: () => media,
		rewriteHistory: (map) => history.rewrite(map),
		install(update) {
			state.installs += 1;
			if (show) show.index = update.slideAt(fields.slides, show.index, update.fields.slides);
			history.rewrite(update.step);
			fields = update.fields;
			media = new Map([...media, ...update.mediaUrls]);
			handler = update.handler;
		},
		isDirty: () => state.dirty,
		markDirty: () => void (state.dirty = true),
		saved,
		isBusy: () => state.busy,
		slideShow: () => show && { ...show, slideId: fields.slides[show.index]?.id },
		serialize,
		load: () => ({}),
		translate: (key) => (key === 'pptx.common.languageTag' ? 'en' : key),
		view: () => ({
			storage: view().storage,
			fileName: view().fileName,
			isNew: view().newDocument !== undefined,
			isLoaded: !state.loading,
			isShared: state.shared,
			isProtected: state.protected,
			canEdit: view().canEdit,
			isEnabled: state.enabled,
		}),
		documents: cloud,
		onStatus: (status) => statuses.push(status),
	});
	const load = async (content: Uint8Array): Promise<void> => {
		state.loading = true;
		state.loads += 1;
		replacement.loadStarted();
		live.sync();
		const next = new PptxHandler();
		const data = await next.load(content.slice().buffer, {
			recoveryCopy: isRecoveredPresentation(content),
		});
		const partition = partitionTemplateElements(data.slides);
		handler?.dispose();
		handler = next;
		fields = {
			...deckFieldsOf(data, data.tableStyleMap),
			slides: partition.slides,
			templates: partition.templateElementsBySlideId,
		};
		history.clear();
		state.dirty = false;
		state.loading = false;
		live.sync();
		replacement.loaded();
	};
	const replacement = createDeckReplacement({
		isDirty: () => state.dirty,
		saves: progress,
		dialog: () => ({ t: (key: string) => key, host: root }) as never,
		onError: () => undefined,
		stored: {
			load,
			slide: () => 0,
			goTo: () => undefined,
			isShared: () => state.shared,
			documents: cloud,
		},
		live,
	});
	cloud.subscribe(live.sync);
	if (!isHosts) cloud.open(file.opened);
	await load(bytes);

	const step = (): LiveDeckStep => ({
		slides: fields.slides.map(cloneSlide),
		templates: cloneTemplateElementsBySlideId(fields.templates as Record<string, PptxElement[]>),
		sections: fields.sections,
		theme: undefined,
	});
	const put = ({ slides, templates, sections }: LiveDeckStep) => {
		fields = {
			...fields,
			slides: slides.map(cloneSlide),
			templates: templates as Record<string, PptxElement[]>,
			...(sections && { sections }),
		};
		// Some viewers tell of the edit first, and of the unsaved state after it.
		live.sync();
		state.dirty = true;
		live.sync();
	};
	return {
		file,
		root,
		live,
		cloud,
		state,
		statuses,
		replacement,
		load,
		get slides() {
			return fields.slides;
		},
		get fields() {
			return fields;
		},
		get media() {
			return media;
		},
		get handler() {
			return handler;
		},
		edit(change: (slides: PptxSlide[]) => PptxSlide[]) {
			history.record(step(), 'edit');
			fields = { ...fields, slides: change(fields.slides) };
			state.dirty = true;
			live.sync();
		},
		undo() {
			const result = history.undo(step());
			if (result) put(result.snapshot);
		},
		redo() {
			const result = history.redo(step());
			if (result) put(result.snapshot);
		},
		set(next: Partial<typeof state>) {
			Object.assign(state, next);
			live.sync();
		},
		get show() {
			return show;
		},
		/** Starts a slide show, or changes something of it; undefined ends it. */
		present(next: Partial<NonNullable<typeof show>> | undefined) {
			const start = { index: 0, isKeptUpdated: true, isAtRest: true, isPlaying: false };
			show = next && { ...start, ...show, ...next };
			live.sync();
		},
		setHost(next: typeof host) {
			host = next;
			live.sync();
		},
		/** File > Save; `during` runs when the file is stored, and nobody knows of it yet. */
		async save(during?: () => unknown) {
			const { storage, fileName } = view();
			const saving = fields;
			const deck = replacement.saveStarted();
			return deliverPresentationResult({
				storage:
					storage && during
						? Object.create(storage, {
								save: {
									value: async (...args: Parameters<DocumentStorage['save']>) => {
										const result = await storage.save(...args);
										await during();
										return result;
									},
								},
							})
						: storage,
				bytes: await serialize(),
				format: 'pptx',
				fileName: fileName ?? 'presentation.pptx',
				sourceName: fileName,
				reason: 'save',
				open: { deck, isEdited: () => fields !== saving, saved },
			});
		},
		close() {
			live.dispose();
			handler?.dispose();
			root.remove();
		},
	};
}

// The code that combines two versions loads on first use. Loaded here, a slow machine cannot
// still be loading it when a test that holds the clock has given up waiting.
await Promise.all([import('ooxml-core/opc/merge-packages'), import('ooxml-core/pptx/merge-format')]);
