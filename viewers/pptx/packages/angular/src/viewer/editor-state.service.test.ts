import { Injector, runInInjectionContext, signal } from '@angular/core';
import type { DeckStyleHandler } from 'ooxml-ui/pptx';
import { buildInlineTextCommitPatch, createDeckStyleHost, SLIDE_TEMPLATES } from 'ooxml-ui/pptx';
import type { ChartPptxElement, PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { createChartElement } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { CollaborationService } from './collaboration.service';
import { EditorStateService } from './editor-state.service';
import { LoadContentService } from './load-content.service';
import { ViewerCanvasEditingService } from './viewer-canvas-editing.service';
import { ViewerDialogsService } from './viewer-dialogs.service';
import { ViewerFormatPainterService } from './viewer-format-painter.service';

function element(id: string, x = 0, y = 0): PptxElement {
	return { type: 'shape', id, name: '', x, y, width: 100, height: 50 } as PptxElement;
}

function group(id: string, children: PptxElement[]): PptxElement {
	return {
		type: 'group',
		id,
		name: '',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		children,
	} as PptxElement;
}

function slide(id: string, elements: PptxElement[]): PptxSlide {
	return { id, rId: id, slideNumber: 1, elements } as PptxSlide;
}

/** A room whose last slide edit could be undone. */
function fakeRoom() {
	return {
		getSnapshot: () => ({ canUndo: true, canRedo: false }),
		subscribe: () => () => {},
		undo: vi.fn(),
		redo: vi.fn(),
		stopCapturing: vi.fn(),
		clear: vi.fn(),
		destroy: vi.fn(),
	};
}

function service(): EditorStateService {
	const svc = new EditorStateService();
	svc.setSlides([slide('s1', [element('a'), element('b'), element('c')])]);
	return svc;
}

/** The loader signals every undo snapshot reads (the theme and each master's theme part). */
function themeSignals() {
	return {
		theme: signal(undefined),
		themeColorMap: signal(undefined),
		slideMasters: signal([]),
		themeOptions: signal([]),
		notesMaster: signal(undefined),
		handoutMaster: signal(undefined),
	};
}

describe('undo of Home > Layout and of New Slide from a layout', () => {
	const L1 = 'ppt/slideLayouts/slideLayout1.xml';
	const L2 = 'ppt/slideLayouts/slideLayout2.xml';
	const L3 = 'ppt/slideLayouts/slideLayout3.xml';

	/** The core contract: the slide at `index` is replaced in the array it is given, and returned. */
	function inPlaceService() {
		const svc = new EditorStateService();
		svc.setSlides([{ ...slide('s1', []), layoutPath: L1 }]);
		const handler = {
			applyLayoutToSlide: vi.fn(async (index: number, layoutPath: string, slides: PptxSlide[]) => {
				const updated = { ...slides[index]!, layoutPath, layoutName: 'Remapped' };
				slides[index] = updated;
				return updated;
			}),
			getTemplateElementsForSlide: vi.fn().mockResolvedValue([]),
		};
		const headerFooter = signal({});
		Object.assign(svc, { loader: { getHandler: () => handler, headerFooter, ...themeSignals() } });
		return svc;
	}

	it('one Undo takes back one layout pick', async () => {
		const svc = inPlaceService();
		await svc.applyLayout(0, L2);
		await svc.applyLayout(0, L3);
		svc.undo();
		expect(svc.slides()[0]?.layoutPath).toBe(L2);
		svc.undo();
		expect(svc.slides()[0]?.layoutPath).toBe(L1);
		expect(svc.canUndo()).toBeFalsy();
	});

	it('keeps an edit made to the new slide while its layout loads', async () => {
		const svc = new EditorStateService();
		svc.setSlides([{ ...slide('s1', []), layoutPath: L1 }]);
		let layoutArrives: () => void = () => {};
		const handler = {
			applyLayoutToSlide: vi.fn(async (index: number, layoutPath: string, slides: PptxSlide[]) => {
				await new Promise<void>((resolve) => {
					layoutArrives = resolve;
				});
				return { ...slides[index]!, layoutPath, layoutName: 'Remapped' };
			}),
			getTemplateElementsForSlide: vi.fn().mockResolvedValue([element('layout-art')]),
		};
		Object.assign(svc, {
			loader: { getHandler: () => handler, headerFooter: signal({}), ...themeSignals() },
		});

		svc.addSlide(0, L2);
		await vi.waitFor(() => expect(handler.applyLayoutToSlide).toHaveBeenCalledOnce());
		svc.slides.set(
			svc
				.slides()
				.map((each, index) => (index === 1 ? { ...each, elements: [element('typed')] } : each)),
		);
		layoutArrives();
		const inserted = () => svc.slides()[1]!;
		await vi.waitFor(() => expect(svc.templateElementsBySlideId()[inserted().id]).toHaveLength(1));
		expect(inserted().elements.map((item) => item.id)).toStrictEqual(['typed']);
		expect(inserted().layoutName).toBeUndefined();
	});

	// A collaborator's insertion arriving while the layout loads rebuilds every
	// slide object and can shift the new slide's index; the layout's placeholders still land on it.
	describe('while a collaborator edits the deck', () => {
		const placeholderIds = ['title', 'subtitle'];

		function mountDeck() {
			const svc = new EditorStateService();
			svc.setSlides([{ ...slide('s1', []), layoutPath: L1 }]);
			let layoutArrives: () => void = () => {};
			const handler = {
				applyLayoutToSlide: vi.fn(
					async (index: number, layoutPath: string, slides: PptxSlide[]) => {
						const draft = slides[index]!;
						await new Promise<void>((resolve) => {
							layoutArrives = resolve;
						});
						return {
							...draft,
							layoutPath,
							layoutName: 'Title Slide',
							elements: placeholderIds.map((id) => element(id)),
						};
					},
				),
				getTemplateElementsForSlide: vi.fn().mockResolvedValue([]),
			};
			Object.assign(svc, {
				loader: { getHandler: () => handler, headerFooter: signal({}), ...themeSignals() },
			});
			svc.addSlide(0, L2);
			return { svc, handler, arrive: () => layoutArrives() };
		}

		/** What `applyRemoteSlides` does on a remote change: every slide is a new object. */
		const rebuilt = (slides: PptxSlide[]) =>
			slides.map((each) => JSON.parse(JSON.stringify(each)) as PptxSlide);

		const elementIds = (svc: EditorStateService, id: string) =>
			svc
				.slides()
				.find((each) => each.id === id)
				?.elements.map((item) => item.id);

		it('places the placeholders when a remote change rebuilt the slide objects meanwhile', async () => {
			const { svc, handler, arrive } = mountDeck();
			await vi.waitFor(() => expect(handler.applyLayoutToSlide).toHaveBeenCalledOnce());
			const id = svc.slides()[1]!.id;
			svc.applyRemoteSlides(rebuilt(svc.slides()));
			arrive();
			await vi.waitFor(() => expect(svc.templateElementsBySlideId()[id]).toBeDefined());
			expect(elementIds(svc, id)).toStrictEqual(placeholderIds);
		});

		it("places the placeholders on its own slide when a collaborator's slide took its index", async () => {
			const { svc, handler, arrive } = mountDeck();
			await vi.waitFor(() => expect(handler.applyLayoutToSlide).toHaveBeenCalledOnce());
			const id = svc.slides()[1]!.id;
			const next = rebuilt(svc.slides());
			next.splice(1, 0, { ...slide('remote-new', []), slideNumber: 2 });
			svc.applyRemoteSlides(next);
			arrive();
			await vi.waitFor(() => expect(svc.templateElementsBySlideId()[id]).toBeDefined());
			expect(svc.slides().map((each) => each.id)).toStrictEqual(['s1', 'remote-new', id]);
			expect(elementIds(svc, id)).toStrictEqual(placeholderIds);
			expect(elementIds(svc, 'remote-new')).toStrictEqual([]);
		});

		it("reads the layout's pictures for a slide that a collaborator added", async () => {
			const { svc, handler } = mountDeck();
			const artwork = [element('layout-pic')];
			const followSlideLayout = vi.fn().mockResolvedValue(artwork);
			Object.assign(handler, { slideLayoutPath: () => undefined, followSlideLayout });
			svc.applyRemoteSlides([
				...rebuilt(svc.slides()),
				{ ...slide('remote-new', []), slideNumber: 3, layoutPath: L2 },
			]);
			await vi.waitFor(() =>
				expect(svc.templateElementsBySlideId()['remote-new']).toStrictEqual(artwork),
			);
			expect(followSlideLayout.mock.calls).toStrictEqual([['remote-new', L2]]);
			// The layout came from the room: the slide has its path in this page's file from now on.
			const arrived = [element('layout-arrived')];
			followSlideLayout.mockResolvedValue(arrived);
			const here = 'ppt/slideLayouts/slideLayout12.xml';
			svc.applyRemoteSlides(
				rebuilt(svc.slides()).map((each) =>
					each.id === 'remote-new' ? { ...each, layoutPath: here } : each,
				),
			);
			await vi.waitFor(() =>
				expect(svc.templateElementsBySlideId()['remote-new']).toStrictEqual(arrived),
			);
		});
	});

	it('one Undo takes back a new slide from a layout', async () => {
		const svc = inPlaceService();
		svc.addSlide(0, L2);
		await vi.waitFor(() => expect(svc.slides()[1]?.layoutName).toBe('Remapped'));
		svc.undo();
		expect(svc.slides().map((each) => each.id)).toStrictEqual(['s1']);
		expect(svc.canUndo()).toBeFalsy();
	});
});

describe('layout artwork hydration', () => {
	it('hydrates a newly inserted slide before any save or reload', async () => {
		const svc = service();
		const artwork = [element('layout-art')];
		const handler = {
			applyLayoutToSlide: vi.fn(async (index: number, path: string, slides: PptxSlide[]) => ({
				...slides[index],
				layoutPath: path,
				elements: [element('placeholder')],
			})),
			getTemplateElementsForSlide: vi.fn().mockResolvedValue(artwork),
		};
		// The undo snapshot records the loader's theme and masters, so the stub has them (none loaded).
		Object.assign(svc, {
			loader: {
				getHandler: () => handler,
				theme: () => undefined,
				themeColorMap: () => undefined,
				slideMasters: () => [],
				notesMaster: () => undefined,
				handoutMaster: () => undefined,
			},
		});

		svc.addSlide(0, 'layout-new');
		const insertedId = svc.slides()[1].id;
		await vi.waitFor(() =>
			expect(svc.templateElementsBySlideId()[insertedId]).toStrictEqual(artwork),
		);

		expect(handler.getTemplateElementsForSlide).toHaveBeenCalledWith(insertedId);
		expect(svc.slides()[1].elements.map((item) => item.id)).toStrictEqual(['placeholder']);
	});

	it('replaces inherited artwork using the handler without adding it to slide content', async () => {
		const svc = service();
		const updated = { ...svc.slides()[0], layoutPath: 'layout-new' };
		const artwork = [element('layout-new-art')];
		const handler = {
			applyLayoutToSlide: vi.fn().mockResolvedValue(updated),
			getTemplateElementsForSlide: vi.fn().mockResolvedValue(artwork),
		};
		// The undo snapshot records the loader's theme and masters, so the stub has them (none loaded).
		Object.assign(svc, {
			loader: {
				getHandler: () => handler,
				theme: () => undefined,
				themeColorMap: () => undefined,
				slideMasters: () => [],
				notesMaster: () => undefined,
				handoutMaster: () => undefined,
			},
		});
		svc.templateElementsBySlideId.set({ s1: [element('layout-old-art')] });

		await svc.applyLayout(0, 'layout-new');

		expect(handler.getTemplateElementsForSlide).toHaveBeenCalledWith('s1');
		expect(svc.templateElementsBySlideId().s1).toStrictEqual(artwork);
		expect(svc.slides()[0].elements.map((item) => item.id)).toStrictEqual(['a', 'b', 'c']);
		expect(svc.canUndo()).toBeTruthy();
	});

	it('does not overwrite a replacement slide while artwork is loading', async () => {
		const svc = service();
		let resolveArtwork!: (elements: PptxElement[]) => void;
		const handler = {
			applyLayoutToSlide: vi.fn().mockResolvedValue(svc.slides()[0]),
			getTemplateElementsForSlide: vi.fn(
				() =>
					new Promise<PptxElement[]>((resolve) => {
						resolveArtwork = resolve;
					}),
			),
		};
		// The undo snapshot records the loader's theme and masters, so the stub has them (none loaded).
		Object.assign(svc, {
			loader: {
				getHandler: () => handler,
				theme: () => undefined,
				themeColorMap: () => undefined,
				slideMasters: () => [],
				notesMaster: () => undefined,
				handoutMaster: () => undefined,
			},
		});
		const applying = svc.applyLayout(0, 'layout-new');
		await vi.waitFor(() => expect(handler.getTemplateElementsForSlide).toHaveBeenCalledWith('s1'));
		svc.slides.set([slide('replacement', [])]);
		resolveArtwork([element('layout-new-art')]);
		await applying;

		expect(svc.slides()[0].id).toBe('replacement');
		expect(svc.templateElementsBySlideId().s1).toBeUndefined();
	});
});

describe('editorStateService align', () => {
	// PowerPoint aligns a lone object to the slide. Outside DI the service has
	// no loader (and so no canvas size), which is the "unknown slide size" case;
	// the loader is stubbed to cover the wired-up case.
	it('aligns a lone element to the slide when the loader knows the canvas size', () => {
		const svc = new EditorStateService();
		Object.assign(svc, {
			loader: {
				canvasSize: () => ({ width: 960, height: 540 }),
				headerFooter: () => ({}),
				theme: () => undefined,
				themeColorMap: () => undefined,
				getHandler: () => null,
				slideMasters: () => [],
				notesMaster: () => undefined,
				handoutMaster: () => undefined,
			},
		});
		svc.setSlides([slide('s1', [element('a', 30, 20), element('b', 300, 200)])]);
		svc.selectedIds.set(['a']);
		svc.alignSelected(0, 'centerH');
		expect(svc.slides()[0].elements[0].x).toBe(430);
		svc.alignSelected(0, 'bottom');
		expect(svc.slides()[0].elements[0].y).toBe(490);
		expect(svc.slides()[0].elements[1]).toMatchObject({ x: 300, y: 200 });
		expect(svc.canUndo()).toBeTruthy();
	});

	it('leaves a lone element alone when the slide size is unknown', () => {
		const svc = new EditorStateService();
		svc.setSlides([slide('s1', [element('a', 30, 20)])]);
		svc.selectedIds.set(['a']);
		svc.alignSelected(0, 'left');
		expect(svc.slides()[0].elements[0].x).toBe(30);
		expect(svc.canUndo()).toBeFalsy();
	});
});

describe('editorStateService', () => {
	it.each([false, true])(
		'retires using authoritative connected text, never the accepted cache (active: %s)',
		(active) => {
			const svc = new EditorStateService();
			svc.setSlides([slide('s1', [{ ...element('a'), text: 'Before' } as PptxElement])]);
			const injector = Injector.create({
				providers: [
					{ provide: EditorStateService, useValue: svc },
					{ provide: ViewerDialogsService, useValue: {} },
					{ provide: ViewerFormatPainterService, useValue: {} },
					{
						provide: CollaborationService,
						useValue: { livePatcher: { flush: vi.fn(), isActive: () => false } },
					},
				],
			});
			const controller = runInInjectionContext(injector, () => new ViewerCanvasEditingService());
			controller.bind({
				canEdit: () => true,
				activeSlide: () => svc.slides()[0],
				activeSlideIndex: () => 0,
				activeTemplateElements: () => [],
			});
			controller.onTextEditStart('a');
			controller.onTextInput({ id: 'a', text: 'Accepted local' });
			controller.onListSession({
				active: true,
				controller: {
					checkModel: () => true,
					readAccepted: () =>
						active
							? {
									elementId: 'a',
									text: 'Accepted local plus peer',
									textSegments: [{ text: 'Accepted local plus peer', style: {} }],
								}
							: undefined,
					read: () => ({ kind: 'unsupported', reason: 'inactive-session', text: '' }),
					dispose: vi.fn(),
					format: vi.fn(),
					refresh: vi.fn(),
					readSelection: vi.fn(),
				} as unknown as Parameters<ViewerCanvasEditingService['onListSession']>[0]['controller'],
			});
			if (!active) {
				svc.setSlides([
					slide('s1', [{ ...element('a'), text: 'Accepted local plus peer' } as PptxElement]),
				]);
			}
			controller.suspendInlineEdit();
			expect(svc.slides()[0].elements[0]).toMatchObject({ text: 'Accepted local plus peer' });
			expect(controller.editingId()).toBeNull();
			expect(svc.canUndo()).toBeFalsy();
		},
	);

	it.each([false, true])(
		'retains only accepted inline input when permission is revoked (rich: %s)',
		(rich) => {
			const svc = new EditorStateService();
			svc.setSlides([slide('s1', [{ ...element('a'), text: 'Before' } as PptxElement])]);
			const flush = vi.fn();
			const patchText = vi.fn();
			let canEdit = true;
			const injector = Injector.create({
				providers: [
					{ provide: EditorStateService, useValue: svc },
					{ provide: ViewerDialogsService, useValue: {} },
					{ provide: ViewerFormatPainterService, useValue: {} },
					{
						provide: CollaborationService,
						useValue: { livePatcher: { flush, patchText, isActive: () => canEdit } },
					},
				],
			});
			const controller = runInInjectionContext(injector, () => new ViewerCanvasEditingService());
			controller.bind({
				canEdit: () => canEdit,
				activeSlide: () => svc.slides()[0],
				activeSlideIndex: () => 0,
				activeTemplateElements: () => [],
			});
			controller.onTextEditStart('a');
			controller.onTextInput({ id: 'a', text: 'Draft written before' });
			const text = 'Draft written before readiness paused';
			const textSegments = [{ text, style: { bold: true }, paragraphLevel: 1 }];
			controller.onTextInput({
				id: 'a',
				text,
				snapshot: rich ? { elementId: 'a', text, textSegments } : undefined,
			});
			canEdit = false;
			controller.onTextInput({ id: 'a', text: 'Forbidden paused input' });
			controller.onTextCommit({ id: 'a', text: 'Forbidden stale blur' });
			controller.suspendInlineEdit();
			expect(svc.slides()[0].elements[0]).toMatchObject({
				text: 'Draft written before readiness paused',
			});
			expect(controller.editingId()).toBeNull();
			expect(controller.readInlineSnapshot()).toBeUndefined();
			expect(patchText).toHaveBeenCalledTimes(2);
			expect(flush).not.toHaveBeenCalled();
			if (rich) {
				expect(svc.slides()[0].elements[0]).toMatchObject({ textSegments });
			}
			controller.onTextEditStart('a');
			expect(controller.editingId()).toBeNull();
			canEdit = true;
			controller.onTextEditStart('a');
			expect(controller.editingId()).toBe('a');
			controller.suspendInlineEdit();
			expect(svc.slides()[0].elements[0]).toMatchObject({
				text: 'Draft written before readiness paused',
			});
		},
	);

	it('commits a current rich snapshot through the canvas controller and history', () => {
		const svc = new EditorStateService();
		const source = {
			...element('a'),
			text: 'Same',
			textSegments: [{ text: 'Same', style: {} }],
		} as PptxElement;
		svc.setSlides([slide('s1', [source])]);
		const flush = vi.fn();
		const injector = Injector.create({
			providers: [
				{ provide: EditorStateService, useValue: svc },
				{ provide: ViewerDialogsService, useValue: {} },
				{ provide: ViewerFormatPainterService, useValue: {} },
				{ provide: CollaborationService, useValue: { livePatcher: { flush } } },
			],
		});
		const controller = runInInjectionContext(injector, () => new ViewerCanvasEditingService());
		controller.bind({
			canEdit: () => true,
			activeSlide: () => svc.slides()[0],
			activeSlideIndex: () => 0,
			activeTemplateElements: () => [],
		});
		const textSegments = [{ text: 'Same', style: { bold: true }, paragraphLevel: 1 }];
		controller.onTextCommit({
			id: 'a',
			text: 'Same',
			snapshot: { elementId: 'a', text: 'Same', textSegments },
		});
		expect(svc.slides()[0].elements[0]).toMatchObject({ textSegments });
		expect(flush).toHaveBeenCalledOnce();
		svc.undo();
		expect(svc.slides()[0].elements[0]).toStrictEqual(source);
		svc.redo();
		expect(svc.slides()[0].elements[0]).toMatchObject({ textSegments });
	});

	it.each(['First\nInserted\nLast', 'Last'])(
		'keeps suffix spacing through the inline commit/history composition for %s',
		(text) => {
			const last = {
				text: 'Last',
				style: { color: '#006600' },
				paragraphProperties: { paragraphSpacingAfter: 10 },
			};
			const target = {
				...element('a'),
				text: 'First\nLast',
				textSegments: [
					{ text: 'First', style: {}, paragraphProperties: { paragraphSpacingAfter: 20 } },
					{ text: '\n', style: {}, isParagraphBreak: true },
					last,
				],
			} as PptxElement;
			const svc = new EditorStateService();
			svc.setSlides([slide('s1', [target])]);
			// The canvas controller composes this shared patch with updateElement.
			svc.updateElement(0, 'a', buildInlineTextCommitPatch(target, text)!);
			expect(svc.slides()[0].elements[0]).toMatchObject({
				text,
				textSegments: expect.arrayContaining([last]),
			});
			svc.undo();
			expect(svc.slides()[0].elements[0]).toMatchObject({ text: 'First\nLast' });
			svc.redo();
			expect(svc.slides()[0].elements[0]).toMatchObject({
				text,
				textSegments: expect.arrayContaining([last]),
			});
		},
	);

	it('manages sections as undoable editor state', () => {
		const svc = new EditorStateService();
		svc.setSlides([slide('s1', []), slide('s2', []), slide('s3', [])]);

		svc.sectionOps.add(1, 'Part 2');
		const sectionId = svc.sections()[0]?.id;
		expect(sectionId).toBeTruthy();
		expect(svc.slides().map((item) => item.sectionId)).toStrictEqual([
			undefined,
			sectionId,
			sectionId,
		]);

		svc.sectionOps.rename(sectionId!, 'Closing');
		expect(svc.sections()[0]?.name).toBe('Closing');
		svc.sectionOps.toggle(sectionId!);
		expect(svc.sections()[0]?.collapsed).toBeTruthy();
		svc.sectionOps.delete(sectionId!);
		expect(svc.sections()).toStrictEqual([]);
		svc.undo();
		expect(svc.sections()[0]?.id).toBe(sectionId);
	});

	it('moves slides between sections with undo support', () => {
		const svc = new EditorStateService();
		const slides = [slide('s1', []), slide('s2', []), slide('s3', [])];
		slides[0].sectionId = 'a';
		slides[1].sectionId = 'b';
		slides[2].sectionId = 'b';
		svc.setSlides(slides, [
			{ id: 'a', name: 'A', slideIds: ['1'] },
			{ id: 'b', name: 'B', slideIds: ['2', '3'] },
		]);

		svc.sectionOps.moveSlides([0], 'b');
		expect(svc.slides()[0]).toMatchObject({ sectionId: 'b', sectionName: 'B' });
		expect(svc.sections()[0].slideIds).toStrictEqual([]);
		expect(svc.sections()[1].slideIds).toStrictEqual(['2', '3', '1']);
		svc.undo();
		expect(svc.slides()[0].sectionId).toBe('a');
	});

	it('clones slides on load (source mutation does not leak in)', () => {
		const svc = new EditorStateService();
		const src = [slide('s1', [element('a')])];
		svc.setSlides(src);
		src[0].elements[0].x = 999;
		expect(svc.slides()[0].elements[0].x).toBe(0);
		expect(svc.dirty()).toBeFalsy();
		expect(svc.canUndo()).toBeFalsy();
	});

	it('toggles selection (single + additive)', () => {
		const svc = service();
		svc.toggleSelect('a', false);
		expect(svc.selectedIds()).toStrictEqual(['a']);
		svc.toggleSelect('b', true);
		expect(svc.selectedIds()).toStrictEqual(['a', 'b']);
		svc.toggleSelect('a', true);
		expect(svc.selectedIds()).toStrictEqual(['b']);
		svc.toggleSelect('b', false);
		expect(svc.selectedIds()).toStrictEqual([]);
	});

	it('deselects what is gone already, without an undo step', () => {
		const svc = service();
		svc.select(['gone']);
		svc.deleteSelected(0);
		expect(svc.selectedIds()).toStrictEqual([]);
		expect(svc.canUndo()).toBeFalsy();
		expect(svc.dirty()).toBeFalsy();
	});

	it('deletes the selection and supports undo/redo', () => {
		const svc = service();
		svc.select(['b']);
		svc.deleteSelected(0);
		expect(svc.slides()[0].elements.map((e) => e.id)).toStrictEqual(['a', 'c']);
		expect(svc.dirty()).toBeTruthy();
		expect(svc.canUndo()).toBeTruthy();
		expect(svc.undoLabel()).toBe('Delete');

		svc.undo();
		expect(svc.slides()[0].elements.map((e) => e.id)).toStrictEqual(['a', 'b', 'c']);
		expect(svc.canRedo()).toBeTruthy();

		svc.redo();
		expect(svc.slides()[0].elements.map((e) => e.id)).toStrictEqual(['a', 'c']);
	});

	it('moves the selection and undoes the move', () => {
		const svc = service();
		svc.select(['a']);
		svc.moveSelectedBy(0, 10, 5);
		expect(svc.slides()[0].elements[0]).toMatchObject({ x: 10, y: 5 });
		svc.undo();
		expect(svc.slides()[0].elements[0]).toMatchObject({ x: 0, y: 0 });
	});

	it('duplicates the selection and selects the copies', () => {
		const svc = service();
		svc.select(['a']);
		svc.duplicateSelected(0);
		expect(svc.slides()[0].elements).toHaveLength(4);
		expect(svc.selectedIds()).toHaveLength(1);
		// The new id is not one of the originals.
		expect(['a', 'b', 'c']).not.toContain(svc.selectedIds()[0]);
	});

	it('joins a copied connector to the copied shapes, by Duplicate and by paste', () => {
		const line = {
			...element('line'),
			type: 'connector',
			shapeStyle: {
				connectorStartConnection: { shapeId: 'a', connectionSiteIndex: 3 },
				connectorEndConnection: { shapeId: 'b', connectionSiteIndex: 1 },
			},
		} as unknown as PptxElement;
		for (const copyAll of [
			(svc: EditorStateService) => svc.duplicateSelected(0),
			(svc: EditorStateService) => {
				svc.copySelected(0);
				svc.paste(0);
			},
		]) {
			const svc = new EditorStateService();
			svc.setSlides([slide('s1', [element('a'), element('b'), line])]);
			svc.select(['a', 'b', 'line']);
			copyAll(svc);
			const [, , , a, b, copy] = svc.slides()[0].elements;
			expect(svc.selectedIds()).toStrictEqual([a.id, b.id, copy.id]);
			expect(copy).toMatchObject({
				type: 'connector',
				shapeStyle: {
					connectorStartConnection: { shapeId: a.id },
					connectorEndConnection: { shapeId: b.id },
				},
			});
			svc.undo();
			expect(svc.slides()[0].elements.map(({ id }) => id)).toStrictEqual(['a', 'b', 'line']);
			expect(svc.canUndo()).toBeFalsy();
		}
	});

	it('does not record a Duplicate that copies nothing', () => {
		const svc = service();
		svc.select(['gone']);
		svc.duplicateSelected(0);
		expect(svc.canUndo()).toBeFalsy();
		expect(svc.selectedIds()).toStrictEqual(['gone']);
	});

	it('reorders z-index (bring to front / send to back)', () => {
		const svc = service();
		svc.select(['a']);
		svc.bringSelectedToFront(0);
		expect(svc.slides()[0].elements.map((e) => e.id)).toStrictEqual(['b', 'c', 'a']);
		svc.sendSelectedToBack(0);
		expect(svc.slides()[0].elements.map((e) => e.id)).toStrictEqual(['a', 'b', 'c']);
	});

	it('no-ops element ops when nothing is selected', () => {
		const svc = service();
		svc.deleteSelected(0);
		expect(svc.slides()[0].elements).toHaveLength(3);
		expect(svc.canUndo()).toBeFalsy();
	});

	it('adds an element and selects it', () => {
		const svc = service();
		svc.addElement(0, element('x', 5, 5));
		const els = svc.slides()[0].elements;
		expect(els.map((e) => e.id)).toStrictEqual(['a', 'b', 'c', 'x']);
		expect(svc.selectedIds()).toStrictEqual(['x']);
		svc.undo();
		expect(svc.slides()[0].elements).toHaveLength(3);
	});

	function deck(): EditorStateService {
		const svc = new EditorStateService();
		svc.setSlides([slide('s1', [element('a')]), slide('s2', [element('b')])]);
		return svc;
	}

	it('adds a blank slide after the given index and renumbers', () => {
		const svc = deck();
		svc.addSlide(0);
		expect(svc.slides()).toHaveLength(3);
		expect(svc.slides()[1].elements).toHaveLength(0);
		expect(svc.slides().map((s) => s.slideNumber)).toStrictEqual([1, 2, 3]);
		svc.undo();
		expect(svc.slides()).toHaveLength(2);
	});

	it('shows the slide it adds through the viewer navigation, wherever New Slide came from', () => {
		const svc = deck();
		const shown: number[] = [];
		svc.bindSlideNavigation((index) => shown.push(index));
		svc.addSlide(0);
		svc.addSlide(2);
		svc.addSlide(9);
		expect(shown).toStrictEqual([1, 3, 4]);
		expect(svc.slides()).toHaveLength(5);
	});

	it('inserts a template slide after the given index with elements and undo support', () => {
		const svc = deck();
		svc.insertSlideFromTemplate(0, 'title');
		expect(svc.slides()).toHaveLength(3);
		// The template slide lands AFTER the given index and carries content.
		const inserted = svc.slides()[1];
		expect(inserted.id).not.toBe('s2');
		expect(inserted.elements.length).toBeGreaterThan(0);
		expect(inserted.backgroundColor).toBeTruthy();
		expect(svc.slides().map((s) => s.slideNumber)).toStrictEqual([1, 2, 3]);
		expect(svc.canUndo()).toBeTruthy();
		expect(svc.undoLabel()).toBe('Insert slide from template');
		svc.undo();
		expect(svc.slides().map((s) => s.id)).toStrictEqual(['s1', 's2']);
	});

	it('inserts a distinct slide for every catalogued template (12 gallery options)', () => {
		expect(SLIDE_TEMPLATES).toHaveLength(12);
		const svc = deck();
		for (const spec of SLIDE_TEMPLATES) {
			svc.insertSlideFromTemplate(0, spec.id);
		}
		expect(svc.slides()).toHaveLength(2 + SLIDE_TEMPLATES.length);
		const ids = svc.slides().map((s) => s.id);
		expect(new Set(ids).size).toBe(ids.length);
	});

	it('deletes a slide but keeps at least one', () => {
		const svc = deck();
		svc.deleteSlide(0);
		expect(svc.slides().map((s) => s.id)).toStrictEqual(['s2']);
		svc.deleteSlide(0);
		// last slide is not deletable
		expect(svc.slides()).toHaveLength(1);
	});

	it('retains package provenance even when the editor replaces the relationship id', () => {
		const svc = service();
		const original = slide('ppt/slides/slide1.xml', [
			createChartElement('line', { categories: ['A'], series: [{ name: 'One', values: [1] }] }),
		]);
		svc.setSlides([original]);
		svc.duplicateSlide(0);
		expect(svc.slides()[1].sourceSlideId).toBe(original.id);
		(svc.slides()[1].elements[0] as ChartPptxElement).chartData!.series[0].values[0] = 2;
		expect((svc.slides()[0].elements[0] as ChartPptxElement).chartData!.series[0].values[0]).toBe(
			1,
		);
	});

	it('duplicates a slide with a fresh id', () => {
		const svc = deck();
		svc.duplicateSlide(0);
		expect(svc.slides()).toHaveLength(3);
		expect(svc.slides()[1].id).not.toBe('s1');
		expect(svc.slides()[1].elements[0].id).not.toBe('a');
		expect(svc.slides()[1].sourceSlideId).toBe('s1');
	});

	it('reorders slides', () => {
		const svc = deck();
		svc.moveSlide(0, 1);
		expect(svc.slides().map((s) => s.id)).toStrictEqual(['s2', 's1']);
	});

	it('copies and pastes elements (offset + fresh ids, selected)', () => {
		const svc = service();
		svc.select(['a']);
		svc.copySelected(0);
		expect(svc.hasClipboard()).toBeTruthy();
		svc.paste(0);
		const els = svc.slides()[0].elements;
		expect(els).toHaveLength(4);
		const pasted = els[3];
		expect(pasted.id).not.toBe('a');
		expect(pasted.x).toBe(20); // original a.x (0) + shared PASTE_OFFSET_PX
		expect(svc.selectedIds()).toStrictEqual([pasted.id]);
	});

	it('asks the browser for the clipboard when nothing was copied here', async () => {
		const read = vi.fn(async () => []);
		vi.stubGlobal('navigator', { clipboard: { read } });
		try {
			const svc = deck();
			const notify = vi.fn();
			let editable = false;
			svc.bindPasteHost({
				notify,
				canEdit: () => editable,
				slideIndex: () => 0,
				root: () => document.body,
			});
			svc.paste(0);
			expect(read).not.toHaveBeenCalled();
			editable = true;
			svc.paste(0);
			expect(read).toHaveBeenCalledOnce();
			// No slide canvas listens to paste events here.
			await vi.waitFor(() => expect(notify).toHaveBeenCalledOnce());
		} finally {
			vi.unstubAllGlobals();
		}
	});

	it('copies a selected member of a group, and undoes a reformat of the paste', () => {
		const svc = new EditorStateService();
		const member = { ...element('member'), text: 'Hi' } as PptxElement;
		svc.setSlides([slide('s1', [group('g', [member])])]);
		svc.select(['member']);
		svc.copySelected(0);
		const entries = svc.pasteWithFormat(0, 'keep-source-formatting');
		expect(entries).toHaveLength(1);
		svc.reformatPasted(0, entries, 'keep-text-only');
		expect(svc.slides()[0].elements[1].type).toBe('text');
		svc.undo();
		expect(svc.slides()[0].elements[1].type).toBe('shape');
		svc.undo();
		expect(svc.slides()[0].elements).toHaveLength(1);
	});

	it('re-ids every descendant of a pasted group, not just the root', () => {
		const svc = new EditorStateService();
		svc.setSlides([slide('s1', [group('g', [element('child-1'), element('child-2')])])]);
		svc.select(['g']);
		svc.copySelected(0);
		svc.paste(0);
		const els = svc.slides()[0].elements;
		expect(els).toHaveLength(2);
		const pastedGroup = els[1] as PptxElement & { children: PptxElement[] };
		expect(pastedGroup.id).not.toBe('g');
		const childIds = pastedGroup.children.map((c) => c.id);
		expect(childIds).not.toContain('child-1');
		expect(childIds).not.toContain('child-2');
		expect(new Set(childIds).size).toBe(2);
	});

	it.each(['plain', 'special'] as const)('pastes %s into the active template layer', (route) => {
		const svc = new EditorStateService();
		svc.setSlides([slide('s1', [group('g', [element('member')]), element('layout-existing')])]);
		svc.select(['g']);
		svc.copySelected(0);
		svc.setEditTemplateMode(true);
		if (route === 'plain') svc.paste(0);
		else svc.pasteWithFormat(0, 'keep-source-formatting');
		expect(svc.slides()[0].elements.map((el) => el.id)).toEqual(['g']);
		const layer = svc.templateElementsBySlideId().s1;
		expect(layer.map((el) => el.id)).toEqual([
			'layout-existing',
			expect.stringMatching(/^layout-/),
		]);
		const pasted = layer[1]!;
		expect(pasted).toMatchObject({ children: [{ id: expect.stringMatching(/^layout-/) }] });
		expect(svc.selectedIds()).toEqual([pasted.id]);
		svc.updateElement(0, pasted.id, { x: 35 });
		expect(svc.templateElementsBySlideId().s1.at(-1)?.x).toBe(35);
		svc.undo();
		svc.undo();
		expect(svc.templateElementsBySlideId().s1).toHaveLength(1);
		svc.redo();
		expect(svc.templateElementsBySlideId().s1.at(-1)?.id).toBe(pasted.id);
	});

	it('copies from the active template and reformats a paste without moving it', () => {
		const svc = new EditorStateService();
		const template = { ...element('layout-example'), text: 'Template source' } as PptxElement;
		svc.setSlides([slide('s1', [template])]);
		svc.setEditTemplateMode(true);
		svc.select([template.id]);
		svc.copySelected(0);
		const entries = svc.pasteWithFormat(0, 'keep-source-formatting');
		expect(entries).toHaveLength(1);
		svc.reformatPasted(0, entries, 'keep-text-only');
		expect(svc.templateElementsBySlideId().s1.at(-1)).toMatchObject({
			type: 'text',
			text: 'Template source',
		});
		svc.setEditTemplateMode(false);
		svc.paste(0);
		expect(svc.templateElementsBySlideId().s1).toHaveLength(2);
		expect(svc.slides()[0].elements[0]?.id).not.toMatch(/^(layout|master)-/);
	});

	it('pastes with use-destination-theme applied, and tracks the toolbar target', () => {
		const svc = service();
		const styled = { ...element('a'), shapeStyle: { fillColor: '#ff0000' } } as PptxElement;
		svc.setSlides([slide('s1', [styled])]);
		svc.select(['a']);
		svc.copySelected(0);
		const entries = svc.pasteWithFormat(0, 'use-destination-theme');
		expect(entries).toHaveLength(1);
		const pasted = svc.slides()[0].elements.at(-1) as PptxElement & {
			shapeStyle?: { fillColor?: string };
		};
		expect(pasted.id).not.toBe('a');
		expect(pasted.shapeStyle?.fillColor).toBeUndefined();
		expect(svc.pasteOptionsToolbar()).toStrictEqual(entries);
	});

	it('pastes a bare text box for keep-text-only', () => {
		const svc = service();
		const withText = { ...element('a'), text: 'Hello' } as PptxElement;
		svc.setSlides([slide('s1', [withText])]);
		svc.select(['a']);
		svc.copySelected(0);
		svc.pasteWithFormat(0, 'keep-text-only');
		const pasted = svc.slides()[0].elements.at(-1);
		expect(pasted).toMatchObject({ type: 'text', text: 'Hello' });
	});

	it('an ordinary paste records itself as the Paste Options toolbar target', () => {
		const svc = service();
		svc.select(['a']);
		svc.copySelected(0);
		svc.paste(0);
		const pastedId = svc.slides()[0].elements.at(-1)?.id;
		expect(svc.pasteOptionsToolbar()).toStrictEqual([
			{ id: pastedId, sourceClone: expect.anything() },
		]);
	});

	it('reformatPasted re-derives every choice from the frozen source clone, never cumulatively', () => {
		const svc = service();
		const styled = {
			...element('a'),
			text: 'Hello',
			shapeStyle: { fillColor: '#ff0000' },
		} as PptxElement;
		svc.setSlides([slide('s1', [styled])]);
		svc.select(['a']);
		svc.copySelected(0);
		const entries = svc.pasteWithFormat(0, 'keep-source-formatting');

		svc.reformatPasted(0, entries, 'keep-text-only');
		expect(svc.slides()[0].elements.at(-1)?.type).toBe('text');

		svc.reformatPasted(0, entries, 'use-destination-theme');
		const reformatted = svc.slides()[0].elements.at(-1) as PptxElement & {
			shapeStyle?: { fillColor?: string };
		};
		expect(reformatted.type).toBe('shape');
		expect(reformatted.shapeStyle?.fillColor).toBeUndefined();
	});

	it('pastes a copy from another file as part of the open one, with a notice', async () => {
		const file = (name: string): PptxHandler => {
			const source = {};
			return {
				copySource: () => source,
				ownsCopySource: (other: unknown) => other === source,
				adoptElements: vi.fn(async (elements: PptxElement[]) => ({
					elements: elements.map((el) => ({ ...el, name })),
					leftOut: ['part'],
					tableStyles: { [name]: { styleId: name } },
				})),
			} as unknown as PptxHandler;
		};
		const [first, second] = [file('first'), file('second')];
		let open = first;
		const changeTableStyles = vi.fn();
		const injector = Injector.create({
			providers: [
				{
					provide: LoadContentService,
					useValue: {
						getHandler: () => open,
						headerFooter: signal({}),
						changeTableStyles,
						...themeSignals(),
					},
				},
			],
		});
		const svc = runInInjectionContext(injector, () => new EditorStateService());
		const notify = vi.fn();
		let [slideIndex, canEdit] = [0, true];
		svc.bindPasteHost({ notify, canEdit: () => canEdit, slideIndex: () => slideIndex });
		svc.setSlides([slide('s1', [element('a')]), slide('s2', [])]);
		svc.select(['a']);
		svc.copySelected(0);
		open = second;
		const done = vi.fn();
		expect(svc.pasteWithFormat(0, 'keep-source-formatting', done)).toEqual([]);
		await vi.waitFor(() => expect(done).toHaveBeenCalledOnce());
		expect(svc.pasteWithFormat(0, 'keep-source-formatting')).toHaveLength(1);
		const [, ...pasted] = svc.slides()[0].elements;
		expect(pasted.map(({ name }) => name)).toEqual(['second', 'second']);
		expect(second.adoptElements).toHaveBeenCalledOnce();
		expect(changeTableStyles).toHaveBeenCalledExactlyOnceWith({ second: { styleId: 'second' } });
		expect(notify).toHaveBeenCalledOnce();

		// Another slide is shown when the paste ends: it still goes to its own, and selects nothing.
		const third = file('third');
		open = third;
		svc.select(['a']);
		svc.pasteWithFormat(0, 'keep-source-formatting', done);
		slideIndex = 1;
		await vi.waitFor(() => expect(svc.slides()[0].elements).toHaveLength(4));
		expect(svc.slides()[1].elements).toEqual([]);
		expect(svc.selectedIds()).toEqual(['a']);
		expect(done).toHaveBeenCalledOnce();

		// It can no longer be edited then: nothing is inserted, and a notice says so.
		open = file('fourth');
		svc.paste(0);
		canEdit = false;
		await vi.waitFor(() =>
			expect(notify).toHaveBeenLastCalledWith(
				expect.objectContaining({ messageKey: 'pptx.paste.stopped' }),
			),
		);
		expect(svc.slides()[0].elements).toHaveLength(4);
	});

	it('cuts elements (copy then delete)', () => {
		const svc = service();
		svc.select(['b']);
		svc.cutSelected(0);
		expect(svc.slides()[0].elements.map((e) => e.id)).toStrictEqual(['a', 'c']);
		svc.paste(0);
		expect(svc.slides()[0].elements).toHaveLength(3);
	});

	// G10 (OpenXML parity audit, D3): a:spLocks/a:grpSpLocks/@noGrouping was
	// parsed but never checked by groupSelected/ungroupSelected.
	it('rejects grouping when a selected shape carries noGrouping', () => {
		const locked = { ...element('a'), locks: { noGrouping: true } };
		const svc = new EditorStateService();
		svc.setSlides([slide('s1', [locked, element('b', 200)])]);
		svc.select(['a', 'b']);
		svc.groupSelected(0);
		expect(svc.slides()[0].elements.map((el) => el.type)).toStrictEqual(['shape', 'shape']);
		expect(svc.dirty()).toBeFalsy();
	});

	it('groups an unlocked selection normally', () => {
		const svc = service();
		svc.select(['a', 'b']);
		svc.groupSelected(0);
		expect(svc.slides()[0].elements.some((el) => el.type === 'group')).toBeTruthy();
	});

	it('refuses to ungroup a group whose own noGrouping lock is set', () => {
		const locked = {
			...group('g', [element('c1'), element('c2', 200)]),
			locks: { noGrouping: true },
		};
		const svc = new EditorStateService();
		svc.setSlides([slide('s1', [locked])]);
		svc.select(['g']);
		svc.ungroupSelected(0);
		expect(svc.slides()[0].elements).toStrictEqual([locked]);
		expect(svc.dirty()).toBeFalsy();
	});

	it('ungroups an unlocked group normally', () => {
		const svc = new EditorStateService();
		svc.setSlides([slide('s1', [group('g', [element('c1'), element('c2', 200)])])]);
		svc.select(['g']);
		svc.ungroupSelected(0);
		expect(svc.slides()[0].elements.some((el) => el.type === 'group')).toBeFalsy();
	});
});

describe('editorStateService updateSlide', () => {
	it('drops the loaded picture path when the background picture is removed', () => {
		const svc = new EditorStateService();
		svc.setSlides([
			{
				...slide('s1', []),
				backgroundImage: 'blob:loaded',
				backgroundImagePath: 'ppt/media/image1.png',
			},
		]);

		svc.updateSlide(0, { backgroundImage: undefined });

		expect(svc.slides()[0]).not.toHaveProperty('backgroundImagePath');
		expect(svc.slides()[0]?.backgroundImage).toBeUndefined();
	});
});

describe('updateElements', () => {
	it('patches several elements as one undo step', () => {
		const svc = service();
		svc.updateElements(0, [
			{ id: 'a', patch: { x: 10 } },
			{ id: 'b', patch: { x: 20 } },
		]);
		const xs = () => svc.slides()[0].elements.map((el) => el.x);
		expect(xs()).toEqual([10, 20, 0]);
		svc.undo();
		expect(xs()).toEqual([0, 0, 0]);
	});
});

describe('a collaborator during a Design gallery preview', () => {
	it('changes the deck behind the preview, which is the one that is shared', () => {
		const svc = new EditorStateService();
		const filled = (backgroundColor: string, notes?: string): PptxSlide[] => [
			{ ...slide('s1', []), backgroundColor, ...(notes ? { notes } : {}) },
		];
		svc.setSlides(filled('red'));
		const handler = {
			applyBackgroundStyleToSlides: (slides: PptxSlide[]) => ({
				slides: slides.map((item) => ({ ...item, backgroundColor: 'blue' })),
				templateElementsBySlideId: {},
			}),
		};
		// As viewer-deck-style.service.ts puts it together.
		const design = createDeckStyleHost(() => ({
			read: () => ({
				slides: svc.slides() as PptxSlide[],
				templateElementsBySlideId: {},
				theme: undefined,
				themeColorMap: undefined,
			}),
			show: (state) => svc.slides.set(state.slides),
			hold: (on, deck) => {
				svc.heldDeck = deck;
				svc.deckStyleHeld.set(on);
			},
			handler: () => handler as unknown as DeckStyleHandler,
			selectedSlideIds: () => [],
			apply: () => undefined,
		}));
		design.preview({ kind: 'backgroundStyle', styleIndex: 4, scope: 'all' });
		expect(svc.slides()[0]).toMatchObject({ backgroundColor: 'blue' });
		expect(svc.committedSlides()[0]).toMatchObject({ backgroundColor: 'red' });

		svc.applyRemoteSlides(filled('green', 'theirs'));
		expect(svc.slides()[0]).toMatchObject({ backgroundColor: 'blue', notes: 'theirs' });
		expect(svc.committedSlides()[0]).toMatchObject({ backgroundColor: 'green', notes: 'theirs' });

		design.endPreview();
		expect(svc.slides()[0]).toMatchObject({ backgroundColor: 'green', notes: 'theirs' });
		expect(svc.committedSlides()).toBe(svc.slides());
	});
});

describe('undo in the Notes and Handout Master views', () => {
	it('takes back the master edit and not the slide edit before it', () => {
		const svc = service();
		const notesMaster = signal<{ path: string; backgroundColor?: string } | undefined>(undefined);
		const loader = {
			getHandler: () => null,
			headerFooter: signal({}),
			theme: signal(undefined),
			themeColorMap: signal(undefined),
			slideMasters: signal([]),
			themeOptions: signal([]),
			notesMaster,
			handoutMaster: signal(undefined),
		};
		Object.assign(svc, { loader });
		svc.updateElement(0, 'a', { x: 40 });
		// Opening the view gives the deck its default master; an edit follows.
		notesMaster.set({ path: 'notes' });
		svc.beginTransform('Edit');
		notesMaster.set({ path: 'notes', backgroundColor: '#FF0000' });
		svc.undo();
		expect(notesMaster()).toStrictEqual({ path: 'notes' });
		expect(svc.slides()[0].elements[0].x).toBe(40);
		svc.redo();
		expect(notesMaster()?.backgroundColor).toBe('#FF0000');
		svc.undo();
		svc.undo();
		expect(svc.slides()[0].elements[0].x).toBe(0);
		expect(notesMaster()).toStrictEqual({ path: 'notes' });
	});

	it('takes back a shape moved in Slide Master view', () => {
		const svc = service();
		const master = (x: number) => [{ path: 'master', elements: [{ id: 'title', x }] }];
		const slideMasters = signal(master(0));
		Object.assign(svc, {
			loader: {
				getHandler: () => null,
				headerFooter: signal({}),
				theme: signal(undefined),
				themeColorMap: signal(undefined),
				slideMasters,
				themeOptions: signal([]),
				notesMaster: signal(undefined),
				handoutMaster: signal(undefined),
			},
		});
		svc.updateElement(0, 'a', { x: 40 });
		svc.beginTransform('Edit');
		slideMasters.set(master(12));
		svc.undo();
		expect(slideMasters()[0]!.elements[0]!.x).toBe(0);
		expect(svc.slides()[0].elements[0].x).toBe(40);
		svc.redo();
		expect(slideMasters()[0]!.elements[0]!.x).toBe(12);
	});

	it('leaves the room alone while a master view is open', () => {
		const svc = service();
		const room = fakeRoom();
		svc.attachCollaboration(room);
		svc.setMasterView(true);
		expect(svc.canUndo()).toBeFalsy();
		svc.undo();
		expect(room.undo).not.toHaveBeenCalled();
		svc.setMasterView(false);
		expect(svc.canUndo()).toBeTruthy();
	});
});

/** A clipboard that takes every format. */
function stubClipboardTypes(): string[][] {
	const written: string[][] = [];
	class Item {
		static supports = () => true;
		constructor(data: Record<string, unknown>) {
			written.push(Object.keys(data));
		}
	}
	vi.stubGlobal('ClipboardItem', Item);
	vi.stubGlobal('navigator', { clipboard: { write: async () => undefined } });
	return written;
}
const BETWEEN_WINDOWS = 'web application/x-pptx-viewer-elements+json';

it('copies to other windows and pastes from them only while the host allows it', () => {
	const written = stubClipboardTypes();
	try {
		const handler = {
			copySource: () => handler,
			ownsCopySource: () => true,
		} as unknown as PptxHandler;
		const svc = runInInjectionContext(
			Injector.create({
				providers: [
					{
						provide: LoadContentService,
						useValue: {
							getHandler: () => handler,
							headerFooter: signal({}),
							tableStyleMap: signal({}),
							...themeSignals(),
						},
					},
				],
			}),
			() => new EditorStateService(),
		);
		svc.setSlides([slide('s1', [{ ...element('a'), text: 'Alpha' } as PptxElement])]);
		let isAllowed = true;
		svc.bindPasteHost({
			notify: vi.fn(),
			canEdit: () => true,
			slideIndex: () => 0,
			betweenWindows: () => isAllowed,
		});
		svc.selectedIds.set(['a']);
		svc.copySelected(0);
		expect(written.at(-1)).toContain(BETWEEN_WINDOWS);
		svc.elementPaste()!([{ ...element('b'), text: 'Beta' } as PptxElement]);
		expect(svc.slides()[0]!.elements).toMatchObject([{ text: 'Alpha' }, { text: 'Beta' }]);

		isAllowed = false;
		svc.copySelected(0);
		expect(written.at(-1)).not.toContain(BETWEEN_WINDOWS);
		expect(svc.elementPaste()).toBeUndefined();
	} finally {
		vi.unstubAllGlobals();
	}
});
