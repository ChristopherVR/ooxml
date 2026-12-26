import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	PptxHandler,
	deserializeSlidePackageClipboard,
	SLIDE_PACKAGE_CLIPBOARD_MIME,
} from 'ooxml-core/pptx';
import * as Y from 'yjs';

import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { configureCollaborationMedia, readSlidesFromYDoc } from './collaboration-sync';
import { createSlidePackageClipboard } from './slide-package-clipboard';
import type {
	SlidePackageClipboardPaste,
	SlidePackageClipboardSnapshot,
} from './slide-package-clipboard';
import { fontsLeftOutToast, IMPORT_NOT_SHARED_TOAST } from './slide-import-notice';
import { clearInPageSlidePackage, readInPageSlidePackage } from './slide-package-page-store';

class FakeItem {
	static supports = () => true;
	constructor(readonly blobs: Record<string, Blob | Promise<Blob>>) {}
	get types() {
		return Object.keys(this.blobs);
	}
	async getType(type: string) {
		return this.blobs[type]!;
	}
}
function transport() {
	let items: FakeItem[] = [];
	const clipboard = {
		write: vi.fn(async (value: FakeItem[]) => {
			await Promise.all(value.flatMap((item) => Object.values(item.blobs)));
			items = value;
		}),
		read: vi.fn(async () => items),
		readText: vi.fn(async () => 'foreign clipboard text'),
	};
	vi.stubGlobal('ClipboardItem', FakeItem);
	vi.stubGlobal('navigator', { clipboard });
	return clipboard;
}
async function deck(label: string): Promise<SlidePackageClipboardSnapshot> {
	const { handler, data, createSlide } = await PptxHandler.createBlank();
	data.slides = [createSlide('Blank').addText(label).build()];
	return { handler, slides: data.slides, templateElementsBySlideId: {}, editable: true };
}
afterEach(() => {
	clearInPageSlidePackage();
	vi.unstubAllGlobals();
	vi.restoreAllMocks();
});

describe('slide package system clipboard controller', () => {
	it('copies a readable preview and isolated package, pastes into another deck and retains old resource ownership', async () => {
		const clipboard = transport(),
			source = await deck('Source'),
			destination = await deck('Destination');
		let current = source;
		const commit = vi.fn((result) => {
			current = {
				...current,
				handler: result.handler,
				slides: result.slides,
				templateElementsBySlideId: result.templateElementsBySlideId,
			};
		});
		const controller = createSlidePackageClipboard({ getSnapshot: () => current, commit });
		const disposed = vi.spyOn(destination.handler, 'dispose');
		await controller.copy([0]);
		const items = await clipboard.read();
		expect(await (await items[0]!.getType('text/plain')).text()).toBe('Source');
		const packageText = await (await items[0]!.getType(SLIDE_PACKAGE_CLIPBOARD_MIME)).text();
		expect(deserializeSlidePackageClipboard(packageText)?.byteLength).toBeGreaterThan(0);
		current = destination;
		await controller.paste(1);
		expect(commit).toHaveBeenCalledOnce();
		expect(current.slides).toHaveLength(2);
		expect(current.slides[1]!.elements.find((el) => el.type === 'text')?.text).toBe('Source');
		expect(disposed).not.toHaveBeenCalled();
		controller.dispose();
		expect(disposed).toHaveBeenCalledOnce();
		current.handler.dispose();
		source.handler.dispose();
	});
	it.each([
		[false, 2],
		[true, 1],
	])('brings the masters of reused slides or not: %s', async (useDestinationTheme, masters) => {
		transport();
		const source = await deck('Source');
		const bytes = (await source.handler.save([...source.slides])).slice().buffer as ArrayBuffer;
		source.handler.dispose();
		let current = await deck('Destination');
		const commit = vi.fn((result) => {
			current = { ...current, ...result };
		});
		const controller = createSlidePackageClipboard({ getSnapshot: () => current, commit });
		await controller.importSlides(1, bytes, [0], { useDestinationTheme });
		expect(commit.mock.calls[0]![0].data.slideMasters).toHaveLength(masters);
		expect(
			current.slides.map(({ elements }) => 'text' in elements[0]! && elements[0].text),
		).toEqual(['Destination', 'Source']);
		controller.dispose();
		current.handler.dispose();
	});
	it.each([false, true])('brings table styles and keeps edited ones (room: %s)', async (shared) => {
		transport();
		const BRAND = '{11111111-2222-3333-4444-555555555555}';
		const OWN = '{22222222-2222-3333-4444-555555555555}';
		const style = (id: string, color: string) => ({
			styleId: id,
			styleName: id,
			wholeTblFill: { type: 'solid' as const, color },
		});
		const { handler: maker, data, createSlide } = await PptxHandler.createBlank();
		data.slides = [
			createSlide('Blank')
				.addTable({ rows: [{ cells: [{ text: 'Cell' }] }] }, { x: 0, y: 0, width: 200, height: 80 })
				.build(),
		];
		const table = data.slides[0]!.elements.find((element) => element.type === 'table')!;
		if (table.type !== 'table') throw new Error('No table');
		table.tableData = { ...table.tableData!, tableStyleId: BRAND };
		const saved = await maker.save(data.slides, {
			tableStyles: { [BRAND]: style(BRAND, '#AA0000') } as never,
		});
		maker.dispose();

		let current: SlidePackageClipboardSnapshot = {
			...(await deck('Destination')),
			tableStyles: {
				tableStyles: { [OWN]: style(OWN, '#00AA00') } as never,
				tableStylesToDelete: [BRAND],
			},
		};
		const commit = vi.fn((result: SlidePackageClipboardPaste) => {
			current = { ...current, ...result, tableStyles: current.tableStyles };
		});
		const notify = vi.fn();
		const doc = shared ? new Y.Doc() : undefined;
		if (doc) {
			configureCollaborationMedia(doc, { storage: 'host-only' });
			reconcileSlidesInYDoc([...current.slides], doc, {
				createMap: () => new Y.Map(),
				createArray: () => new Y.Array(),
				createText: () => new Y.Text(),
			});
		}
		const controller = createSlidePackageClipboard({
			getSnapshot: () => current,
			getCollaborationDoc: () => doc,
			commit,
			notify,
		});
		await controller.importSlides(1, saved.slice().buffer as ArrayBuffer, [0], {
			useDestinationTheme: false,
		});
		const result = commit.mock.calls[0]![0];
		expect(result.tableStyles?.tableStyleMap[BRAND]).toMatchObject({ styleId: BRAND });
		expect(result.tableStyles?.tableStyleMap[OWN]).toBe(current.tableStyles?.tableStyles?.[OWN]);
		expect(result.tableStyles?.tableStylesToDelete).toEqual([]);
		expect(result.embeddedFonts).toBeUndefined();
		expect(notify.mock.calls).toEqual(shared ? [[IMPORT_NOT_SHARED_TOAST]] : []);
		controller.dispose();
		current.handler.dispose();
		doc?.destroy();
	});
	it('names the fonts that a notice is about, a few of them', () => {
		expect(fontsLeftOutToast([])).toBeUndefined();
		const toast = fontsLeftOutToast([
			{ reason: 'fontLicence', font: 'Brand' },
			{ reason: 'fontLicence', font: 'Brand' },
			...Array.from({ length: 9 }, (_, index) => ({
				reason: 'fontSize' as const,
				font: index === 0 ? 'x'.repeat(99) : `F${index}`,
			})),
		]);
		expect(toast?.details).toEqual([
			{ key: 'pptx.slideImport.fontLicence', params: { fonts: 'Brand' } },
			{
				key: 'pptx.slideImport.fontSize',
				params: { fonts: `${'x'.repeat(40)}…, F1, F2, F3, F4, F5, F6, F7, …` },
			},
		]);
	});
	it('keeps a slide deleted before the paste for an undo', async () => {
		transport();
		const source = await deck('Source');
		const destination = await deck('Destination');
		const added = async (id: string) => {
			const { slides, handler } = await deck(id);
			handler.dispose();
			return { ...slides[0]!, id, rId: '' };
		};
		const [kept, gone] = [await added('kept'), await added('gone')];
		let current: SlidePackageClipboardSnapshot = source;
		const controller = createSlidePackageClipboard({
			getSnapshot: () => current,
			commit: (result) => {
				current = { ...current, ...result };
			},
		});
		await controller.copy([0]);
		await destination.handler.save([...destination.slides, kept, gone]);
		current = { ...destination, slides: [...destination.slides, kept] };
		const before = current.slides;
		await controller.paste(2);
		const bytes = await current.handler.save([...before, gone]);
		const { slides } = await new PptxHandler().load(bytes.slice().buffer as ArrayBuffer);
		expect(
			slides.map(({ elements }) => elements.find((element) => element.type === 'text')?.text),
		).toEqual(['Destination', 'kept', 'gone']);
		controller.dispose();
	});
	it('adds the slide picture when it renders and keeps the package when it does not', async () => {
		const clipboard = transport(),
			current = await deck('Source');
		const png = new Blob([new Uint8Array([137, 80])], { type: 'image/png' });
		const renderSlidePng = vi.fn(async () => png);
		const controller = createSlidePackageClipboard({
			getSnapshot: () => current,
			commit: vi.fn(),
			renderSlidePng,
		});
		await controller.copy([0]);
		expect(renderSlidePng).toHaveBeenCalledWith(0);
		expect((await clipboard.read())[0]!.types).toContain('image/png');
		renderSlidePng.mockResolvedValueOnce(null as unknown as Blob);
		await controller.copy([0]);
		const types = (await clipboard.read())[0]!.types;
		expect(types).toContain(SLIDE_PACKAGE_CLIPBOARD_MIME);
		expect(types).not.toContain('image/png');
		controller.dispose();
		current.handler.dispose();
	});
	it('reports clipboard permission failures and refuses foreign text without local fallback', async () => {
		const clipboard = transport(),
			current = await deck('Source'),
			commit = vi.fn();
		const controller = createSlidePackageClipboard({ getSnapshot: () => current, commit });
		// A denied permission refuses every write, including the retries without the rich formats.
		clipboard.write.mockRejectedValue(new Error('Clipboard permission denied'));
		await expect(controller.copy([0])).rejects.toThrow('Clipboard permission denied');
		expect(readInPageSlidePackage()).toBeNull();
		await expect(controller.paste(0)).rejects.toThrow('does not contain copied');
		expect(commit).not.toHaveBeenCalled();
		controller.dispose();
		current.handler.dispose();
	});
	it('rejects an asynchronous paste when the editable document changes', async () => {
		const clipboard = transport(),
			current = await deck('Source'),
			commit = vi.fn();
		let snapshot = current;
		const controller = createSlidePackageClipboard({ getSnapshot: () => snapshot, commit });
		await controller.copy([0]);
		const originalRead = clipboard.read.getMockImplementation()!;
		clipboard.read.mockImplementationOnce(async () => {
			snapshot = { ...current, slides: [...current.slides] };
			return originalRead();
		});
		await expect(controller.paste(1)).rejects.toThrow('Presentation changed');
		expect(commit).not.toHaveBeenCalled();
		controller.dispose();
		current.handler.dispose();
	});
	it.each([false, true])(
		'rejects paste across a strict room revision (reverted: %s)',
		async (revert) => {
			const clipboard = transport();
			const current = await deck('Destination');
			const doc = new Y.Doc();
			const factories = {
				createMap: () => new Y.Map(),
				createArray: () => new Y.Array(),
				createText: () => new Y.Text(),
			};
			configureCollaborationMedia(doc, { storage: 'host-only' });
			reconcileSlidesInYDoc(current.slides, doc, factories);
			const commit = vi.fn();
			const controller = createSlidePackageClipboard({
				getSnapshot: () => current,
				getCollaborationDoc: () => doc,
				commit,
			});
			try {
				await controller.copy([0]);
				const save = vi.spyOn(current.handler, 'save');
				const originalRead = clipboard.read.getMockImplementation()!;
				clipboard.read.mockImplementationOnce(async () => {
					const [slide] = readSlidesFromYDoc(doc);
					reconcileSlidesInYDoc([{ ...slide!, notes: 'Host notes' }], doc, factories);
					if (revert) reconcileSlidesInYDoc([slide!], doc, factories);
					return originalRead();
				});
				await expect(controller.paste(1)).rejects.toThrow('Presentation changed');
				expect(save).not.toHaveBeenCalled();
				expect(commit).not.toHaveBeenCalled();
				expect(readSlidesFromYDoc(doc)[0]?.notes).toBe(revert ? undefined : 'Host notes');
			} finally {
				controller.dispose();
				current.handler.dispose();
				doc.destroy();
			}
		},
	);
	it('keeps the package in the page when the browser has no custom clipboard formats (Safari)', async () => {
		const clipboard = transport();
		vi.stubGlobal(
			'ClipboardItem',
			class extends FakeItem {
				static override supports = (type: string) => !type.startsWith('web ');
			},
		);
		const source = await deck('Source'),
			destination = await deck('Destination');
		let current = source;
		const commit = vi.fn((result) => {
			current = { ...current, handler: result.handler, slides: result.slides };
		});
		const controller = createSlidePackageClipboard({ getSnapshot: () => current, commit });
		await controller.copy([0]);
		const items = await clipboard.read();
		// Other applications get the text as plain text, HTML and RTF where the browser offers them.
		expect(items[0]!.types).toEqual(['text/plain', 'text/html', 'text/rtf']);
		expect(await (await items[0]!.getType('text/plain')).text()).toBe('Source');
		expect(await (await items[0]!.getType('text/html')).text()).toContain('Source');
		expect(await (await items[0]!.getType('text/rtf')).text()).toContain('Source');
		expect(readInPageSlidePackage()?.preview).toBe('Source');
		current = destination;
		await controller.paste(1);
		expect(commit).toHaveBeenCalledOnce();
		expect(current.slides[1]!.elements.find((el) => el.type === 'text')?.text).toBe('Source');
		controller.dispose();
		current.handler.dispose();
		source.handler.dispose();
		destination.handler.dispose();
	});
	it('copies and pastes in the page without ClipboardItem and when the system read is refused', async () => {
		const writeText = vi.fn(async () => undefined);
		const readText = vi.fn(async () => Promise.reject(new Error('NotAllowedError')));
		vi.stubGlobal('navigator', { clipboard: { writeText, readText } });
		const current = await deck('Source'),
			commit = vi.fn();
		const controller = createSlidePackageClipboard({ getSnapshot: () => current, commit });
		await controller.copy([0]);
		expect(writeText).toHaveBeenCalledWith('Source');
		await controller.paste(1);
		expect(commit).toHaveBeenCalledOnce();
		expect(commit.mock.calls[0]![0].slides).toHaveLength(2);
		clearInPageSlidePackage();
		await expect(controller.paste(1)).rejects.toThrow('NotAllowedError');
		controller.dispose();
		current.handler.dispose();
	});
});
