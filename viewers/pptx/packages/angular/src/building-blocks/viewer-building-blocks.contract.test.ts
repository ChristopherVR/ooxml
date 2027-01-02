/**
 * The shared building-blocks parity contract (`shared/test-utils/building-blocks-contract.mjs`)
 * run against the Angular blocks: the real toolbar, slides pane and canvas components over one
 * `ViewerBuildingBlocks`, plus the behaviour that is specific to this binding.
 */
import path from 'node:path';

import { Component, signal, ViewChild } from '@angular/core';
import type { ComponentFixture } from '@angular/core/testing';
import { TestBed } from '@angular/core/testing';
import { By } from '@angular/platform-browser';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService, TranslateService } from '@ngx-translate/core';
import JSZip from 'jszip';
import { FIND_MATCH_ATTRIBUTE } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { restorePackageRoom } from '../../../../../../src/core/pptx/__tests__/helpers/package-collaboration';
import { translationsEn } from '../../../../../../src/ui/src/pptx/i18n/translations-en';
import {
	buildingBlocksContractDeck,
	runBuildingBlocksContract,
} from '../../../shared/test-utils/building-blocks-contract.mjs';
import type { BuildingBlocksContractOptions } from '../../../shared/test-utils/building-blocks-contract.mjs';
import {
	runShowFullScreenContract,
	runShowInkContract,
} from '../../../shared/test-utils/building-blocks-show-ink-contract.mjs';
import type { ShowInkContractHarness } from '../../../shared/test-utils/building-blocks-show-ink-contract.mjs';
import { runExternalContentContract } from '../../../shared/test-utils/external-content-contract.mjs';
import type { ExternalContentContractHarness } from '../../../shared/test-utils/external-content-contract.mjs';
import * as publicApi from '../public-api';
import { resolveViewerComponentResources } from '../viewer/component-resources.test-support';
import { EmbeddedFontsService } from '../viewer/embedded-fonts.service';
import { ExternalContentBarComponent } from '../viewer/external-content-bar.component';
import { ModalDialogComponent } from '../viewer/modal-dialog.component';
import { PresentationAnnotationOverlayComponent } from '../viewer/presentation-annotation-overlay.component';
import { PresentationOverlayComponent } from '../viewer/presentation-overlay.component';
import { declareSignalFields } from '../viewer/signal-inputs.test-support';
import { SlideCanvasComponent } from '../viewer/slide-canvas.component';
import { SlidesPanelComponent } from '../viewer/slides-panel.component';
import { ViewerOptionsService } from '../viewer/viewer-options.service';
import { BuildingBlocksCanvasComponent } from './canvas.component';
import { BuildingBlocksShowComponent } from './show.component';
import { BuildingBlocksSlidesPaneComponent } from './slides-pane.component';
import { BuildingBlocksToolbarComponent } from './toolbar.component';
import type { ViewerBuildingBlocksOptions } from './types';
import {
	createViewerBuildingBlocks,
	VIEWER_BUILDING_BLOCKS_PROVIDERS,
} from './viewer-building-blocks';

@Component({
	selector: 'test-blocks-host',
	standalone: true,
	providers: [...VIEWER_BUILDING_BLOCKS_PROVIDERS],
	imports: [
		BuildingBlocksToolbarComponent,
		BuildingBlocksSlidesPaneComponent,
		BuildingBlocksCanvasComponent,
		BuildingBlocksShowComponent,
		ExternalContentBarComponent,
	],
	template: `
		@if (blocks.externalContent().barVisible) {
			<pptx-external-content-bar
				(enable)="blocks.externalContent().enable()"
				(closeBar)="blocks.externalContent().close()"
			/>
		}
		<pptx-building-blocks-toolbar [blocks]="blocks" />
		<pptx-slides-pane [blocks]="blocks" style="display: block; width: 200px" />
		<pptx-building-blocks-canvas
			[blocks]="blocks"
			style="display: block; width: 640px; height: 360px"
		/>
		@if (withShow()) {
			<pptx-building-blocks-show [blocks]="blocks" />
		}
	`,
})
class BlocksHostComponent {
	readonly options = signal<ViewerBuildingBlocksOptions>({});
	readonly withShow = signal(false);
	readonly blocks = createViewerBuildingBlocks(() => this.options());
}

const tick = () =>
	new Promise<void>((resolve) => {
		setTimeout(resolve, 0);
	});

beforeAll(async () => {
	declareSignalFields(BlocksHostComponent, path.resolve(import.meta.dirname, '..'));
	// Plain JIT does not see `viewChild()` either: declare the queries as the Angular CLI does. The
	// pen takes its place on the slide from one, the question about the ink its keys from another, and
	// the show its full screen from the last.
	const query = { isSignal: true } as never;
	ViewChild('svg', query)(PresentationAnnotationOverlayComponent.prototype, 'svgRef');
	ViewChild('panel', query)(ModalDialogComponent.prototype, 'panel');
	ViewChild('root', query)(PresentationOverlayComponent.prototype, 'rootRef');
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	await resolveViewerComponentResources();
});

let fixture: ComponentFixture<BlocksHostComponent> | undefined;

afterEach(() => {
	fixture = undefined;
	TestBed.resetTestingModule();
	document.body.replaceChildren();
});

function create(options: ViewerBuildingBlocksOptions, target?: HTMLElement) {
	TestBed.configureTestingModule({
		providers: [provideTranslateService({ fallbackLang: 'en' })],
	});
	TestBed.inject(TranslateService).setTranslation('en', translationsEn);
	TestBed.inject(TranslateService).use('en');
	const created = TestBed.createComponent(BlocksHostComponent);
	fixture = created;
	(target ?? document.body).append(created.nativeElement);
	created.componentInstance.options.set(options);
	created.detectChanges();
	return created;
}

const settle = async () => {
	fixture?.detectChanges();
	await tick();
	fixture?.detectChanges();
};

function angularHarness(): ExternalContentContractHarness & ShowInkContractHarness {
	let host: HTMLElement | undefined;
	return {
		name: 'angular',
		toolbar: true,
		async mount(target, options: BuildingBlocksContractOptions) {
			host = target;
			create(options as ViewerBuildingBlocksOptions, target);
			await settle();
		},
		async update(options) {
			fixture!.componentInstance.options.set(options as ViewerBuildingBlocksOptions);
			await settle();
		},
		actions: () => fixture!.componentInstance.blocks.actions(),
		state: () => fixture!.componentInstance.blocks.state(),
		externalContent: () => fixture!.componentInstance.blocks.externalContent(),
		slides: () => fixture!.componentInstance.blocks.shell.editor.slides(),
		async clickPictures() {
			host!.querySelector<HTMLButtonElement>('[data-control="insertImage"]')!.click();
			await settle();
		},
		settle,
		destroy: () => fixture?.destroy(),
		async startShow() {
			const { blocks, withShow } = fixture!.componentInstance;
			withShow.set(true);
			await settle();
			expect(blocks.startShow()).toBe(true);
			await settle();
		},
	};
}

it('feeds the stock canvas and rail package media from the restored room only', async () => {
	const room = await restorePackageRoom();
	const before = Y.encodeStateAsUpdate(room.doc);
	try {
		const created = create({
			content: room.content,
			collaboration: room.config,
			googleFonts: false,
		});
		const shell = created.componentInstance.blocks.shell;
		const canvas = created.debugElement.query(By.directive(BuildingBlocksCanvasComponent));
		const stage: SlideCanvasComponent = canvas.query(
			By.directive(SlideCanvasComponent),
		).componentInstance;
		const rail: SlidesPanelComponent = created.debugElement.query(
			By.directive(SlidesPanelComponent),
		).componentInstance;
		await vi.waitFor(
			async () => {
				await settle();
				expect(stage.slide()?.backgroundImage).toMatch(/^(?:blob:|data:image\/)/u);
				expect(stage.slide()?.id).toBe(room.slide.id);
				expect(rail.deck().map(({ id, backgroundImage }) => ({ id, backgroundImage }))).toEqual([
					{ id: room.slide.id, backgroundImage: stage.slide()?.backgroundImage },
				]);
			},
			{ timeout: 5000 },
		);
		expect(
			shell.editor.slides().map(({ id, backgroundImage }) => ({ id, backgroundImage })),
		).toEqual([{ id: room.slide.id, backgroundImage: undefined }]);
		expect(Y.encodeStateAsUpdate(room.doc)).toEqual(before);
	} finally {
		fixture?.destroy();
		room.dispose();
	}
});

async function mounted(extra: Partial<ViewerBuildingBlocksOptions> = {}) {
	const content = await buildingBlocksContractDeck(PptxHandler);
	const created = create({ content, canEdit: true, ...extra });
	await vi.waitFor(async () => {
		await settle();
		expect(created.componentInstance.blocks.state().slideCount).toBe(2);
	});
	return { created, blocks: created.componentInstance.blocks, content };
}

describe('angular building blocks', () => {
	it('passes the shared building-blocks contract', async () => {
		await runBuildingBlocksContract({
			harness: angularHarness(),
			expect,
			vi,
			Handler: PptxHandler,
			Y,
		});
	}, 60000);

	it('draws the ink of a show and asks about it', async () => {
		await runShowInkContract({ harness: angularHarness(), expect, Handler: PptxHandler });
	}, 60000);

	it('draws and keeps the ink of a show in full screen', async () => {
		await runShowInkContract({
			harness: angularHarness(),
			expect,
			Handler: PptxHandler,
			fullScreen: true,
		});
	}, 60000);

	it.each([false, true])(
		'ends only the full screen of the show (refused: %s)',
		async (refused) => {
			await runShowFullScreenContract({
				harness: angularHarness(),
				expect,
				Handler: PptxHandler,
				refused,
			});
		},
		60000,
	);

	it('asks nothing about the ink of a show in a read-only deck', async () => {
		await runShowInkContract({
			harness: angularHarness(),
			expect,
			Handler: PptxHandler,
			canEdit: false,
		});
	}, 60000);

	it('leaves F5 to the host without the show block, and starts the show with it', async () => {
		const content = await buildingBlocksContractDeck(PptxHandler);
		const created = create({ content, canEdit: true });
		const { blocks, withShow } = created.componentInstance;
		await vi.waitFor(async () => {
			await settle();
			expect(blocks.state().slideCount).toBe(2);
		});
		const pressF5 = () => {
			const event = new KeyboardEvent('keydown', { key: 'F5', bubbles: true, cancelable: true });
			document.body.dispatchEvent(event);
			return event.defaultPrevented;
		};
		expect(blocks.startShow()).toBe(false);
		expect(pressF5()).toBe(false);
		expect(blocks.mode()).toBe('edit');

		withShow.set(true);
		await settle();
		expect(pressF5()).toBe(true);
		await settle();
		expect(blocks.mode()).toBe('present');
		// The show goes with its block.
		withShow.set(false);
		await settle();
		expect(blocks.mode()).toBe('edit');
	}, 30000);

	it('passes the shared security bar contract', async () => {
		await runExternalContentContract({
			harness: angularHarness(),
			expect,
			Handler: PptxHandler,
			JSZip,
		});
	}, 60000);

	it('is exported from the package root', () => {
		expect(publicApi.ExternalContentBarComponent).toBe(ExternalContentBarComponent);
		expect(publicApi.ViewerBuildingBlocks).toBeDefined();
		expect(publicApi.createViewerBuildingBlocks).toBe(createViewerBuildingBlocks);
		expect(publicApi.BuildingBlocksToolbarComponent).toBe(BuildingBlocksToolbarComponent);
		expect(publicApi.BuildingBlocksSlidesPaneComponent).toBe(BuildingBlocksSlidesPaneComponent);
		expect(publicApi.BuildingBlocksCanvasComponent).toBe(BuildingBlocksCanvasComponent);
		expect(publicApi.BuildingBlocksShowComponent).toBe(BuildingBlocksShowComponent);
	});

	it('mounts no ribbon or dialogs and reports not-ready before the deck loads', async () => {
		const content = await buildingBlocksContractDeck(PptxHandler);
		const created = create({ content, canEdit: true });
		expect(created.componentInstance.blocks.actions().availability.insertImage.available).toBe(
			false,
		);
		expect(created.componentInstance.blocks.state()).toMatchObject({
			mode: 'edit',
			loading: true,
			slideCount: 0,
		});
		await vi.waitFor(async () => {
			await settle();
			expect(created.componentInstance.blocks.state().slideCount).toBe(2);
		});
		const root = created.nativeElement as HTMLElement;
		expect(root.querySelector('[data-pptx-viewport]')).not.toBeNull();
		expect(root.querySelector('pptx-ribbon')).toBeNull();
	}, 30000);

	it('marks the matched text of the host find bar, the current match apart', async () => {
		const { created, blocks } = await mounted();
		const marks = () =>
			[
				...(created.nativeElement as HTMLElement).querySelectorAll(`mark[${FIND_MATCH_ATTRIBUTE}]`),
			].map((mark) => [mark.getAttribute(FIND_MATCH_ATTRIBUTE), mark.textContent]);
		blocks.actions().findReplace.setOpen(true);
		blocks.actions().findReplace.setQuery('alpha');
		await vi.waitFor(async () => {
			await settle();
			expect(marks()).toEqual([
				['current', 'Alpha'],
				['match', 'alpha'],
			]);
		});
		blocks.actions().findReplace.next();
		await vi.waitFor(async () => {
			await settle();
			expect(marks()).toEqual([
				['match', 'Alpha'],
				['current', 'alpha'],
			]);
		});
		blocks.actions().findReplace.setOpen(false);
		await vi.waitFor(async () => {
			await settle();
			expect(marks()).toEqual([]);
		});
	}, 30000);

	it('reports unknown-layout when the handler rejects a listed layout', async () => {
		const { blocks } = await mounted();
		const layout = blocks.actions().layout.available[0]!;
		expect(layout).toBeDefined();
		vi.spyOn(blocks.shell.loader.getHandler()!, 'applyLayoutToSlide').mockRejectedValueOnce(
			new Error('broken layout'),
		);
		expect(await blocks.actions().layout.apply(layout.path)).toEqual({
			ok: false,
			code: 'unknown-layout',
		});
		vi.restoreAllMocks();
	}, 30000);

	it('applies new callbacks and permission without a remount', async () => {
		const first = vi.fn();
		const { created, blocks, content } = await mounted({ onDirtyChange: first });
		const second = vi.fn();
		created.componentInstance.options.set({ content, canEdit: true, onDirtyChange: second });
		await settle();
		expect(blocks.actions().smartArt.insert('basicBlockList', ['A'])).toEqual({ ok: true });
		await vi.waitFor(async () => {
			await settle();
			expect(second).toHaveBeenCalledWith(true);
		});
		expect(first).not.toHaveBeenCalled();
		created.componentInstance.options.set({ content, canEdit: false, onDirtyChange: second });
		await settle();
		expect(blocks.state().mode).toBe('preview');
	}, 30000);

	it('locks the Trust Center settings from googleFonts and allowExternalContent live', async () => {
		const { created, blocks, content } = await mounted();
		const store = created.debugElement.injector.get(ViewerOptionsService).store;
		const locked = () => ({
			fonts: store.isLocked('trust', 'allowFontDownloads'),
			external: store.isLocked('trust', 'allowExternalContent'),
		});
		expect(locked()).toEqual({ fonts: false, external: false });
		created.componentInstance.options.set({
			content,
			canEdit: true,
			googleFonts: false,
			allowExternalContent: false,
		});
		await settle();
		expect(locked()).toEqual({ fonts: true, external: true });
		created.componentInstance.options.set({ content, canEdit: true });
		await settle();
		expect(locked()).toEqual({ fonts: false, external: false });
		expect(blocks.state().slideCount).toBe(2);
	}, 30000);

	it('registers the fonts option before the first load and applies changes live', async () => {
		class StubFontFace {
			status = 'unloaded';
			constructor(readonly family: string) {}
			load(): Promise<this> {
				this.status = 'loaded';
				return Promise.resolve(this);
			}
		}
		const faces = new Set<StubFontFace>();
		const fontSet = Object.assign(new EventTarget(), {
			add: (face: StubFontFace) => faces.add(face),
			delete: (face: StubFontFace) => faces.delete(face),
			has: (face: StubFontFace) => faces.has(face),
			forEach: (callback: (face: StubFontFace) => void) => faces.forEach((face) => callback(face)),
		});
		const families = () => [...faces].map((face) => face.family);
		const original = Object.getOwnPropertyDescriptor(document, 'fonts');
		vi.stubGlobal('FontFace', StubFontFace);
		Object.defineProperty(document, 'fonts', { configurable: true, value: fontSet });
		try {
			const content = await buildingBlocksContractDeck(PptxHandler);
			const created = create({
				content,
				canEdit: true,
				fonts: [{ family: 'Host One', data: new Uint8Array([0, 1, 0, 0, 1]) }],
			});
			const service = created.debugElement.injector.get(EmbeddedFontsService);
			await vi.waitFor(async () => {
				await settle();
				expect(created.componentInstance.blocks.state().slideCount).toBe(2);
			});
			// The first options reached the controller ahead of the load, which waited for them.
			expect(families()).toEqual(['Host One']);
			created.componentInstance.options.set({
				content,
				canEdit: true,
				fonts: [{ family: 'Host Two', data: new Uint8Array([0, 1, 0, 0, 2]) }],
			});
			await settle();
			await service.hostFonts.ready;
			expect(families()).toEqual(['Host Two']);
			expect(service.hostFontFamilies()).toEqual(['Host Two']);
			created.destroy();
			expect(families()).toEqual([]);
		} finally {
			vi.unstubAllGlobals();
			if (original) {
				Object.defineProperty(document, 'fonts', original);
			} else {
				delete (document as { fonts?: unknown }).fonts;
			}
		}
	}, 30000);

	it('turns the find and shortcut chords into the host find bar and shortcut help', async () => {
		const onRequest = vi.fn();
		const { blocks } = await mounted({ onRequest });
		document.body.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'f', ctrlKey: true, bubbles: true, cancelable: true }),
		);
		await vi.waitFor(async () => {
			await settle();
			expect(blocks.actions().findReplace.open).toBe(true);
		});
		document.body.dispatchEvent(
			new KeyboardEvent('keydown', { key: '/', ctrlKey: true, bubbles: true, cancelable: true }),
		);
		await vi.waitFor(async () => {
			await settle();
			expect(blocks.actions().shortcuts.open).toBe(true);
		});
		expect(onRequest).toHaveBeenCalledWith({ kind: 'shortcuts', open: true });
	}, 30000);
	it('leaves slideshow-start shortcuts to a host that only mounts building blocks', async () => {
		await mounted();
		for (const shiftKey of [false, true]) {
			const event = new KeyboardEvent('keydown', {
				key: 'Enter',
				metaKey: true,
				shiftKey,
				bubbles: true,
				cancelable: true,
			});
			document.body.dispatchEvent(event);
			expect(event.defaultPrevented).toBe(false);
		}
	}, 30000);
});
