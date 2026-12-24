// @vitest-environment jsdom
// A drawing that is open while others store changes of it, with the real merger and storage session.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createVsdx, editVsdx, parseVsdx, type VisioEdit } from 'ooxml-core/visio';
import type { DocumentSaveMeta } from 'ooxml-core/embedding';
import type { ViewerEvents } from 'ooxml-core/visio/ui';
import { conflictDialog, sharedFile } from '../files/__fixtures__/shared-file';
import type { LiveStatus } from '../files/live-document';
import { mountViewer } from './binding';

const realTimeout = setTimeout;
/** Lets `ms` go by quickly; the work that is started meanwhile takes the time it takes. */
async function pause(ms: number): Promise<void> {
	for (let gone = 0; gone < ms; gone += 100) {
		await vi.advanceTimersByTimeAsync(100);
		await new Promise((resolve) => realTimeout(resolve, 5));
	}
}
async function until(check: () => unknown): Promise<void> {
	for (let tries = 0; ; tries++) {
		try {
			await check();
			return;
		} catch (error) {
			if (tries > 800) throw error;
			await pause(100);
		}
	}
}
const box = (shapeId: string, text: string, x = 2, pageId = '0'): VisioEdit => ({
	type: 'create-rectangle',
	pageId,
	shapeId,
	x,
	y: Number(shapeId),
	width: 1,
	height: 1,
	text,
});
const write = (shapeId: string, text: string): VisioEdit => ({
	type: 'replace-plain-text',
	pageId: '0',
	shapeId,
	text,
});
const move = (shapeId: string, x: number): VisioEdit => ({
	type: 'move-shape',
	pageId: '0',
	shapeId,
	x,
	y: 3,
});
const remove = (shapeId: string): VisioEdit => ({ type: 'delete-shape', pageId: '0', shapeId });
const page = (name: string): VisioEdit => ({
	type: 'insert-page',
	pageId: '1',
	afterPageId: '0',
	name,
});
type Shapes = { shapes: { id: string; text?: { plainText: string } }[] };
const shown = (document: unknown) =>
	(document as { pages: Shapes[] }).pages[0]!.shapes.map(({ text }) => text?.plainText);
const pagesIn = ({ pages }: Awaited<ReturnType<typeof parseVsdx>>) =>
	pages.map(({ name, shapes }) => `${name}: ${shapes.map((s) => s.text.plainText.trim()).join()}`);
const texts = async (bytes: Uint8Array) => shown(await parseVsdx(bytes));
const change = async (bytes: Uint8Array, ...edits: VisioEdit[]) =>
	(await editVsdx(bytes, edits)).bytes;

/** What the element makes by itself is parsed and edited here: the test has no workers. */
function mount() {
	const viewer = mountViewer(document.body.appendChild(document.createElement('div')));
	vi.spyOn(viewer.controller, 'parser').mockImplementation(parseVsdx);
	type Edit = (bytes: Uint8Array, commands: Parameters<typeof editVsdx>[1]) => Promise<unknown>;
	vi.spyOn(viewer.controller as unknown as { editor: Edit }, 'editor').mockImplementation(
		async (bytes, commands) => {
			const result = await editVsdx(bytes, commands);
			return { ...result, document: await parseVsdx(result.bytes) };
		},
	);
	return viewer;
}

async function open({
	canEdit = true,
	isLive = true,
	isTold = true,
	base = undefined as Uint8Array | undefined,
} = {}) {
	base ??= await change(await createVsdx(), box('1', 'one'), box('2', 'two'), box('3', 'three'));
	const file = sharedFile('Plan.vsdx', 'vsdx', base, { isLive });
	const metas: DocumentSaveMeta[] = [];
	const { storage } = file.opened;
	const store = storage.save;
	if (!isTold) {
		const { watch } = storage.live!;
		storage.live!.watch = () => watch(() => {});
	}
	storage.save = (bytes, meta) => {
		metas.push(meta);
		return store(bytes, meta);
	};
	const viewer = mount();
	const { element, controller } = viewer;
	const states: LiveStatus['state'][] = [];
	element.addEventListener('live-status', (event) =>
		states.push((event as CustomEvent<LiveStatus>).detail.state),
	);
	const commands = vi.fn();
	element.addEventListener('file-command', commands);
	await element.openCloudFile({ ...file.opened, canEdit });
	if (isLive) await until(() => expect(file.followers()).toBe(1));
	const root = element.shadowRoot!;
	const bar = () =>
		(
			root.querySelector('office-ui-title-bar') as unknown as {
				state: { status: string; autosave?: { enabled: boolean; stateLabel: string } };
			}
		).state;
	return {
		file,
		element,
		controller,
		root,
		states,
		metas,
		commands,
		bar,
		base,
		edit: (...edits: VisioEdit[]) => controller.applyEdits(edits),
		read: () => shown(element.document),
		pages: () => pagesIn(controller.state.document!),
		selected: () => controller.state.selectedShapes.map(({ id }) => id),
		dirty: () => controller.state.edit.dirty,
		remote: async (...edits: VisioEdit[]) =>
			file.changeRemotely(await change(file.stored(), ...edits)),
		until,
	};
}

beforeEach(() => {
	vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'Date'] });
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
});
afterEach(() => {
	for (const element of document.querySelectorAll('visio-viewer')) element.destroy();
	document.body.replaceChildren();
	vi.restoreAllMocks();
	vi.useRealTimers();
});

describe('<visio-viewer> with live changes', () => {
	it('shows what others store and keeps the selection, page, zoom and focus', async () => {
		const at = await open();
		at.controller.setZoom(2);
		at.controller.selectShapes([{ id: '2', name: '', pageId: '0' }]);
		at.root.querySelector<SVGGElement>('[data-shape-id="2"]')!.focus();
		await at.remote(write('3', 'theirs'), move('2', 6));
		await at.until(() => expect(at.read()).toEqual(['one', 'two', 'theirs']));
		expect(at.selected()).toEqual(['2']);
		expect((at.root.activeElement as SVGElement).dataset.shapeId).toBe('2');
		expect(at.controller.state.zoom).toBe(2);
		expect(at.dirty()).toBe(false);
		expect(at.file.saves()).toBe(0);
		expect(at.bar()).toMatchObject({ status: 'Saved to OneDrive', autosave: { enabled: true } });
	});

	it('keeps unsaved edits and their undo, and saves both', async () => {
		const at = await open();
		await at.edit(write('1', 'mine'));
		await at.remote(write('3', 'theirs'));
		await at.until(() => expect(at.read()).toEqual(['mine', 'two', 'theirs']));
		await at.until(() => expect(at.dirty()).toBe(false));
		expect(await texts(at.file.stored())).toEqual(['mine', 'two', 'theirs']);
		expect(at.metas.map(({ isAutomatic }) => isAutomatic)).toEqual([true]);
		expect(at.commands).not.toHaveBeenCalled();
		await at.controller.undo();
		expect(at.read()).toEqual(['one', 'two', 'theirs']);
		expect(at.controller.state.edit).toMatchObject({ canUndo: false, canRedo: true });
		await at.controller.redo();
		expect(at.read()).toEqual(['mine', 'two', 'theirs']);
	});

	it('shows what an automatic save was combined with, and undo takes back the own edit', async () => {
		// Nobody tells about the newer version, so the save meets it.
		const at = await open({ isTold: false });
		await at.edit(write('1', 'mine'));
		at.controller.selectShapes([{ id: '2', name: '', pageId: '0' }]);
		await at.remote(write('3', 'theirs'));
		await at.until(() => expect(at.read()).toEqual(['mine', 'two', 'theirs']));
		expect(at.dirty()).toBe(false);
		expect(at.selected()).toEqual(['2']);
		expect(await texts(at.file.stored())).toEqual(['mine', 'two', 'theirs']);
		expect(at.root.querySelector('[data-save-notice]')).toBeNull();
		await at.controller.undo();
		expect(at.read()).toEqual(['one', 'two', 'theirs']);
		await at.until(() => expect(at.dirty()).toBe(false));
		expect(await texts(at.file.stored())).toEqual(['one', 'two', 'theirs']);
	});

	it('follows its own shape when others added one under the same number', async () => {
		const at = await open();
		await at.edit(box('4', 'mine'));
		at.controller.selectShapes([{ id: '4', name: '', pageId: '0' }]);
		at.root.querySelector<SVGGElement>('[data-shape-id="4"]')!.focus();
		await at.remote(box('4', 'theirs', 5));
		await at.until(() => expect(at.read()).toHaveLength(5));
		const [now] = at.selected();
		const { shapes } = (at.element.document as unknown as { pages: Shapes[] }).pages[0]!;
		expect(shapes.find(({ id }) => id === now)?.text?.plainText).toBe('mine');
		expect((at.root.activeElement as SVGElement).dataset.shapeId).toBe(now);
		await at.controller.undo();
		expect(at.read()).toEqual(['one', 'two', 'three', 'theirs']);
		expect(at.selected()).toEqual([]);
	});

	it('stays on its own page when the version has another one with its number and name', async () => {
		const at = await open();
		await at.edit(page('Plan'));
		at.controller.setPage(1);
		await at.edit(box('1', 'mine', 2, '1'));
		at.controller.selectShapes([{ id: '1', name: '', pageId: '1' }]);
		const theirs = await change(at.file.stored(), page('Plan'));
		at.file.changeRemotely(await change(theirs, box('1', 'theirs', 2, '1')));
		await at.until(() =>
			expect(at.pages()).toEqual(['Page-1: one,two,three', 'Plan.2: mine', 'Plan: theirs']),
		);
		const { document, pageIndex, selectedShapes } = at.controller.state;
		expect(document!.pages[pageIndex]).toMatchObject({ id: '2', name: 'Plan.2' });
		expect(selectedShapes).toMatchObject([{ id: '1', pageId: '2' }]);
		await at.controller.undo();
		expect(at.pages()).toEqual(['Page-1: one,two,three', 'Plan.2: ', 'Plan: theirs']);
		await at.controller.undo();
		expect(at.pages()).toEqual(['Page-1: one,two,three', 'Plan: theirs']);
		await at.controller.redo();
		await at.controller.redo();
		expect(at.pages().sort()).toEqual(['Page-1: one,two,three', 'Plan.2: mine', 'Plan: theirs']);
		await at.until(() => expect(at.dirty()).toBe(false));
		expect(pagesIn(await parseVsdx(at.file.stored())).sort()).toEqual(at.pages().sort());
	});

	it('does not take a new page for the deleted one whose number it has', async () => {
		const start = await change(
			await change(await createVsdx(), page('Plan')),
			box('1', 'old', 2, '1'),
		);
		const at = await open({ base: await change(start, box('1', 'one')) });
		await at.edit(write('1', 'mine'));
		at.controller.setPage(1);
		at.controller.selectShapes([{ id: '1', name: '', pageId: '1' }]);
		let theirs = await change(at.file.stored(), { type: 'delete-page', pageId: '1' });
		theirs = await change(theirs, page('Costs'));
		at.file.changeRemotely(await change(theirs, box('1', 'new', 5, '1')));
		await at.until(() => expect(at.pages()).toEqual(['Page-1: mine', 'Costs: new']));
		expect(at.selected()).toEqual([]);
		await at.controller.undo();
		expect(at.pages()).toEqual(['Page-1: one', 'Costs: new']);
		await at.controller.redo();
		expect(at.pages()).toEqual(['Page-1: mine', 'Costs: new']);
	});

	it('loses no edit that is made while a version is on its way', async () => {
		const at = await open();
		const edits: Promise<void>[] = [];
		at.element.addEventListener('live-status', (event) => {
			const { state } = (event as CustomEvent<LiveStatus>).detail;
			if ((state === 'receiving' || state === 'saving') && edits.length < 3)
				edits.push(at.edit(write('1', `mine ${edits.length + 1}`)));
		});
		await at.remote(write('3', 'theirs'));
		await at.until(() => {
			expect(edits).toHaveLength(3);
			expect(at.dirty()).toBe(false);
			expect(at.states.at(-1)).toBe('live');
		});
		// None was refused because of the version.
		await Promise.all(edits);
		await at.until(() => expect(at.read()).toEqual(['mine 3', 'two', 'theirs']));
		expect(await texts(at.file.stored())).toEqual(['mine 3', 'two', 'theirs']);
	});

	it('drops what is gone from the selection', async () => {
		const at = await open();
		at.controller.selectShapes([
			{ id: '1', name: '', pageId: '0' },
			{ id: '2', name: '', pageId: '0' },
		]);
		await at.remote(remove('1'));
		await at.until(() => expect(at.read()).toEqual(['two', 'three']));
		expect(at.selected()).toEqual(['2']);
	});

	it('receives into a read-only drawing, which it never saves', async () => {
		const at = await open({ canEdit: false });
		await at.remote(write('3', 'theirs'));
		await at.until(() => expect(at.read()).toEqual(['one', 'two', 'theirs']));
		expect(at.controller.canEdit).toBe(false);
		expect(at.bar().status).toBe('Read-only');
		expect(at.file.saves()).toBe(0);
	});

	it('keeps edits while the file is locked and says so', async () => {
		const at = await open();
		at.file.lock(true);
		await at.edit(write('1', 'mine'));
		await at.until(() => expect(at.states).toContain('locked'));
		expect(at.dirty()).toBe(true);
		expect(at.bar().status).toBe('Waiting to save');
		const notice = () =>
			at.root.querySelector<HTMLElement & { state: { message: string } }>('office-ui-message-bar');
		await at.until(() => expect(notice()?.state.message).toContain('in use in another app'));
		await at.remote(write('3', 'theirs'));
		await at.until(() => expect(at.read()).toEqual(['mine', 'two', 'theirs']));
		at.file.lock(false);
		await at.until(() => expect(at.dirty()).toBe(false));
		expect(await texts(at.file.stored())).toEqual(['mine', 'two', 'theirs']);
		await at.until(() => expect(notice()).toBeNull());
	});

	it('waits for File > Save where both changed the same place', async () => {
		const at = await open();
		await at.edit(write('2', 'mine'));
		await at.remote(write('2', 'theirs'));
		await at.until(() => expect(at.states).toContain('conflict'));
		expect(at.read()).toEqual(['one', 'mine', 'three']);
		expect(at.root.querySelector('office-ui-save-conflict')).toBeNull();
		at.root.querySelector<HTMLButtonElement>('[data-backstage-action="download"]')!.click();
		(await conflictDialog(at.root)).choose('mine');
		await at.until(() => expect(at.dirty()).toBe(false));
		expect(await texts(at.file.stored())).toEqual(['one', 'mine', 'three']);
		await at.until(() => expect(at.states.at(-1)).toBe('live'));
	});

	it('changes nothing while text is typed in a shape', async () => {
		const at = await open();
		at.controller.selectShapes([{ id: '1', name: '', pageId: '0' }]);
		const viewport = at.root.querySelector<HTMLElement>('.viewport')!;
		viewport.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
		expect(at.root.querySelector('[contenteditable], textarea')).not.toBeNull();
		await at.remote(write('3', 'theirs'));
		await pause(1_500);
		expect(at.read()).toEqual(['one', 'two', 'three']);
		(at.root.activeElement as HTMLElement).dispatchEvent(
			new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, composed: true }),
		);
		await at.until(() => expect(at.read()).toEqual(['one', 'two', 'theirs']));
	});

	it('stops with the switch and catches up when it is on again', async () => {
		const at = await open();
		const bar = at.root.querySelector('office-ui-title-bar')!;
		bar.dispatchEvent(new CustomEvent('office-autosave-toggle', { bubbles: true, composed: true }));
		expect(at.states.at(-1)).toBe('off');
		expect(at.bar().autosave).toMatchObject({ enabled: false, stateLabel: 'Off' });
		expect(at.file.followers()).toBe(0);
		await at.edit(write('1', 'mine'));
		await at.remote(write('3', 'theirs'));
		await pause(2_600);
		expect(at.file.saves()).toBe(0);
		expect(at.bar().status).toBe('Unsaved changes');
		at.element.setLiveEnabled(true);
		await at.until(() => expect(at.read()).toEqual(['mine', 'two', 'theirs']));
		await at.until(() => expect(at.dirty()).toBe(false));
	});

	it('remembers setLiveEnabled while the live changes still load', async () => {
		const at = await open({ isLive: false });
		const file = sharedFile('Next.vsdx', 'vsdx', at.base, { isLive: true });
		await at.element.openCloudFile(file.opened);
		at.element.setLiveEnabled(false);
		await at.until(() => expect(at.states).toEqual(['off']));
		expect(file.followers()).toBe(0);
	});

	it('follows a file only while it is open here', async () => {
		const at = await open();
		const host = at.element.parentElement!;
		at.element.remove();
		expect(at.file.followers()).toBe(0);
		host.append(at.element);
		await at.until(() => expect(at.file.followers()).toBe(1));
		await at.element.createBlankDrawing();
		expect(at.file.followers()).toBe(0);
		expect(at.bar().autosave).toBeUndefined();
		await at.edit(box('1', 'new'));
		await pause(2_600);
		expect(at.file.saves()).toBe(0);
	});

	it('does nothing for a storage without live changes', async () => {
		const at = await open({ isLive: false });
		await at.edit(write('1', 'mine'));
		await at.remote(write('3', 'theirs'));
		await pause(2_600);
		expect(at.states).toEqual([]);
		expect(at.bar().autosave).toBeUndefined();
		expect(at.read()).toEqual(['mine', 'two', 'three']);
	});

	it('starts the undo steps anew with a version that cannot be combined', async () => {
		const at = await open();
		await at.edit(write('1', 'mine'));
		await at.until(() => expect(at.dirty()).toBe(false));
		const { default: JSZip } = await import('jszip');
		const zip = await JSZip.loadAsync(await change(at.file.stored(), write('3', 'theirs')));
		zip.file('_xmlsignatures/origin.sigs', '');
		at.file.changeRemotely(await zip.generateAsync({ type: 'uint8array' }));
		await at.until(() => expect(at.read()).toEqual(['mine', 'two', 'theirs']));
		expect(at.controller.state.edit).toMatchObject({ dirty: false, canUndo: false });
	});
});

it('has one status in the element and in the contract', () => {
	const status: LiveStatus = { state: 'live', connection: 'poll', received: 0 };
	const event: ViewerEvents['live-status'] = status;
	const back: LiveStatus = event;
	expect(back).toBe(status);
});
