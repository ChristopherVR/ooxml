// @vitest-environment jsdom
// An approved assistant edit on the real Visio element: it changes the open drawing, it does not
// open another file.
import { afterEach, expect, it, vi } from 'vitest';
import { automationTools, createLiveToolHost, liveEditorFromElement } from 'ooxml-core/automation';
import type {
	DocumentRecoveryEntry,
	DocumentSaveMeta,
	DocumentStorage,
} from 'ooxml-core/embedding';
import { createVsdx, editVsdx, parseVsdx } from 'ooxml-core/visio';
import { mountViewer } from './binding';

afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
	localStorage.removeItem('ooxml-visio-options');
});

const rectangle = (pageId: string, shapeId: string, text = 'Box') => ({
	type: 'create-rectangle' as const,
	pageId,
	shapeId,
	x: 2,
	y: 2,
	width: 1,
	height: 1,
	text,
});
/** Two pages; the shape on the second one is on a layer. */
async function drawing(): Promise<Uint8Array> {
	const pages = await editVsdx(await createVsdx(), [
		{ type: 'insert-page', pageId: '1', afterPageId: '0', name: 'Other' },
	]);
	const { bytes } = await editVsdx(pages.bytes, [rectangle('0', '1'), rectangle('1', '2')]);
	return (
		await editVsdx(bytes, [
			{
				type: 'assign-layers',
				pageId: '1',
				shapeIds: ['2'],
				layerIds: [],
				newLayers: ['Notes'],
			},
		])
	).bytes;
}

function setup(storage?: DocumentStorage) {
	const container = document.createElement('div');
	document.body.append(container);
	const viewer = mountViewer(container, storage ? { storage } : {});
	vi.spyOn(viewer.controller, 'parser').mockImplementation(parseVsdx);
	type Edit = (bytes: Uint8Array, commands: Parameters<typeof editVsdx>[1]) => Promise<unknown>;
	vi.spyOn(viewer.controller as unknown as { editor: Edit }, 'editor').mockImplementation(
		async (bytes, commands) => {
			const result = await editVsdx(bytes, commands);
			return { ...result, document: await parseVsdx(result.bytes) };
		},
	);
	const host = createLiveToolHost(automationTools.visio);
	host.register('plan', liveEditorFromElement('visio', viewer.element));
	const approve = (text = 'Assistant text') =>
		host.call('visio_edit', {
			target: 'plan',
			params: { edits: [{ type: 'replace-plain-text', pageId: '1', shapeId: '2', text }] },
		});
	const text = () =>
		viewer.controller.state.document!.pages.map((page) => page.shapes[0]?.text.plainText);
	return { viewer, element: viewer.element, approve, text };
}
const open = async (element: ReturnType<typeof setup>['element'], storage: DocumentStorage) =>
	element.openCloudFile({
		entry: { id: 'd!1', name: 'Plan.vsdx', type: 'file', kind: 'vsdx' },
		kind: 'vsdx',
		fileName: 'Plan.vsdx',
		bytes: await drawing(),
		canEdit: true,
		storage,
	});

it('leaves the drawing dirty as one undoable edit, with and without earlier edits', async () => {
	const { viewer, element, approve, text } = setup();
	await element.load(await drawing(), 'Plan.vsdx');
	const events: unknown[] = [];
	element.addEventListener('document-load', () => events.push('load'));
	element.addEventListener('dirty-change', (event) =>
		events.push((event as CustomEvent<boolean>).detail),
	);
	element.addEventListener('document-change', (event) =>
		events.push((event as CustomEvent<{ kind: string }>).detail.kind),
	);
	expect((await approve()).changed).toBe(true);
	expect(text()).toEqual(['Box', 'Assistant text']);
	expect(viewer.controller.state.edit.dirty).toBe(true);
	expect(element.fileName).toBe('Plan.vsdx');
	// `edit`, not `remote`: a shared room publishes it.
	expect(events).toEqual([true, 'edit']);

	await viewer.undo();
	expect(text()).toEqual(['Box', 'Box']);
	expect(viewer.controller.state.edit.dirty).toBe(false);

	await viewer.replacePlainText('0', '1', 'Typed');
	await approve();
	expect(text()).toEqual(['Typed', 'Assistant text']);
	expect(viewer.controller.state.edit.dirty).toBe(true);
	await viewer.undo();
	expect(text()).toEqual(['Typed', 'Box']);
	expect(viewer.controller.state.edit.dirty).toBe(true);
	viewer.destroy();
});

it('keeps the page, zoom and layer visibility', async () => {
	const { viewer, element, approve } = setup();
	await element.load(await drawing(), 'Plan.vsdx');
	viewer.controller.setPage(1);
	viewer.controller.setZoom(2);
	viewer.setLayerVisibility('1', '0', false);
	await approve();
	expect(viewer.controller.state).toMatchObject({
		pageIndex: 1,
		zoom: 2,
		layerVisibilityOverrides: [{ pageId: '1', layerId: '0', visible: false }],
	});
	// An edit that takes the page away takes its override along.
	const { bytes } = await editVsdx(element.exportVsdx().bytes, [
		{ type: 'delete-page', pageId: '1' },
	]);
	await element.replaceContent(bytes);
	expect(viewer.controller.state).toMatchObject({ pageIndex: 0, layerVisibilityOverrides: [] });
	viewer.destroy();
});

it('saves a cloud file back to its own storage', async () => {
	const general = vi.fn(async () => undefined);
	const own: DocumentSaveMeta[] = [];
	const { viewer, element, approve } = setup({ save: general });
	await open(element, { save: async (_bytes, meta) => void own.push(meta) });
	await approve();
	element
		.shadowRoot!.querySelector<HTMLButtonElement>('[data-backstage-action="download"]')!
		.click();
	await vi.waitFor(() => expect(own).toHaveLength(1));
	expect(own[0]).toMatchObject({ fileName: 'Plan.vsdx', reason: 'save' });
	expect(general).not.toHaveBeenCalled();
	await vi.waitFor(() => expect(viewer.controller.state.edit.dirty).toBe(false));
	viewer.destroy();
});

it('lets a save already under way finish for the same file', async () => {
	let finish: ((result: { fileName: string }) => void) | undefined;
	const save = vi.fn(() => new Promise<{ fileName: string }>((resolve) => void (finish = resolve)));
	const { viewer, element, approve } = setup({ save });
	await element.load(await drawing(), 'Plan.vsdx');
	await viewer.replacePlainText('0', '1', 'Typed');
	const button = element.shadowRoot!.querySelector<HTMLButtonElement>(
		'[data-backstage-action="download"]',
	)!;
	button.click();
	await vi.waitFor(() => expect(finish).toBeDefined());
	await approve();
	finish!({ fileName: 'Stored.vsdx' });
	await vi.waitFor(() => expect(element.fileName).toBe('Stored.vsdx'));
	expect(viewer.controller.state.edit.dirty).toBe(true);
	viewer.destroy();
});

it('offers the recovery copy of the edit when the stored file is opened again', async () => {
	let kept: DocumentRecoveryEntry | undefined;
	const storage: DocumentStorage = {
		save: async () => undefined,
		readRecovery: async () => kept,
		writeRecovery: async (entry) => void (kept = entry),
		clearRecovery: async () => void (kept = undefined),
	};
	localStorage.setItem('ooxml-visio-options', JSON.stringify({ autoRecover: true }));
	const original = await drawing();
	const first = setup(storage);
	await first.element.load(original, 'Plan.vsdx');
	await first.approve();
	const recover = vi.spyOn(document, 'visibilityState', 'get').mockReturnValue('hidden');
	document.dispatchEvent(new Event('visibilitychange'));
	await vi.waitFor(() => expect(kept?.id).toBe('Plan.vsdx'));
	recover.mockRestore();
	first.viewer.destroy();

	const second = setup(storage);
	await second.element.load(original, 'Plan.vsdx');
	const root = second.element.shadowRoot!;
	await vi.waitFor(() => expect(root.querySelector('.recover-dialog[open]')).not.toBeNull());
	root
		.querySelector('[command="recover-restore"]')!
		.dispatchEvent(new CustomEvent('office-command'));
	await vi.waitFor(() => expect(second.text()).toEqual(['Box', 'Assistant text']));
	second.viewer.destroy();
});

it('is refused when read-only, and over a close or another file that came meanwhile', async () => {
	const { viewer, element } = setup();
	const bytes = await drawing();
	await element.load(bytes, 'Plan.vsdx');
	element.readOnly = true;
	await expect(element.replaceContent(bytes)).rejects.toThrow('read-only');
	element.readOnly = false;

	const superseded = element.replaceContent(bytes);
	const opening = element.load(bytes, 'Next.vsdx');
	await expect(superseded).rejects.toMatchObject({ name: 'AbortError' });
	await opening;
	expect(element.fileName).toBe('Next.vsdx');
	expect(viewer.controller.state.edit.dirty).toBe(false);

	const closed = element.replaceContent(bytes);
	element.remove();
	await expect(closed).rejects.toMatchObject({ name: 'AbortError' });
	expect(viewer.controller.state.edit.dirty).toBe(false);
	viewer.destroy();
});
