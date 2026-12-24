// @vitest-environment jsdom
// Saving a drawing somebody else changed meanwhile, with the real merger and storage session.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createVsdx, editVsdx, parseVsdx } from 'ooxml-core/visio';
import { conflictDialog, sharedFile } from '../files/__fixtures__/shared-file';
import { mountViewer } from './binding';

const box = (shapeId: string, text: string) => ({
	type: 'create-rectangle' as const,
	pageId: '0',
	shapeId,
	x: 2,
	y: Number(shapeId),
	width: 1,
	height: 1,
	text,
});
const write = (shapeId: string, text: string) => ({
	type: 'replace-plain-text' as const,
	pageId: '0',
	shapeId,
	text,
});
const texts = async (bytes: Uint8Array) => shown((await parseVsdx(bytes)) as never);
const shown = (
	document: { pages: { shapes: { text?: { plainText: string } }[] }[] } | null,
) =>
	document!.pages[0]!.shapes.map(({ text }) =>
		text?.runs
			.map((run) => run.text)
			.join('')
			.trim(),
	);

async function open() {
	const base = (
		await editVsdx(await createVsdx(), [box('1', 'one'), box('2', 'two'), box('3', 'three')])
	).bytes;
	const file = sharedFile('Plan.vsdx', 'vsdx', base);
	const container = document.body.appendChild(document.createElement('div'));
	const viewer = mountViewer(container);
	vi.spyOn(viewer.controller, 'parser').mockImplementation(parseVsdx);
	type Edit = (bytes: Uint8Array, commands: Parameters<typeof editVsdx>[1]) => Promise<unknown>;
	vi.spyOn(viewer.controller as unknown as { editor: Edit }, 'editor').mockImplementation(
		async (bytes, commands) => {
			const result = await editVsdx(bytes, commands);
			return { ...result, document: await parseVsdx(result.bytes) };
		},
	);
	await viewer.element.openCloudFile(file.opened);
	const errors: unknown[] = [];
	viewer.element.addEventListener('document-error', (event) =>
		errors.push((event as CustomEvent).detail),
	);
	const root = viewer.element.shadowRoot!;
	return {
		file,
		element: viewer.element,
		root,
		errors,
		edit: (id: string, text: string) => viewer.controller.applyEdits([write(id, text)]),
		read: () => shown(viewer.element.document as never),
		dirty: () => viewer.controller.state.edit.dirty,
		canUndo: () => viewer.controller.state.edit.canUndo,
		remote: async (id: string, text: string) => (await editVsdx(base, [write(id, text)])).bytes,
		asking: () => !!root.querySelector('office-ui-save-conflict'),
		notice: () => root.querySelector('[data-save-notice]'),
		/** Chooses Save and waits until that has led to `outcome`. */
		save(outcome: () => void) {
			root.querySelector<HTMLButtonElement>('[data-backstage-action="download"]')!.click();
			return vi.waitFor(outcome, { timeout: 10_000 });
		},
	};
}

beforeEach(() => {
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
});
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

describe('<visio-viewer> saving over a newer version', () => {
	it('shows the edits of others with its own, saved and without an undo of theirs', async () => {
		const { file, ...at } = await open();
		await at.edit('1', 'mine');
		file.changeRemotely(await at.remote('3', 'theirs'));
		await at.save(() => expect(at.dirty()).toBe(false));
		expect(at.errors).toEqual([]);
		expect(at.read()).toEqual(['mine', 'two', 'theirs']);
		expect(at.canUndo()).toBe(false);
		expect(at.element.fileName).toBe('Plan.vsdx');
		expect(at.notice()).not.toBeNull();
		await at.edit('3', 'agreed');
		await at.save(() => expect(at.dirty()).toBe(false));
		expect(await texts(file.stored())).toEqual(['mine', 'two', 'agreed']);
		expect(at.notice()).toBeNull();
	});

	it('keeps later edits, stays unsaved, and combines right the next time', async () => {
		const { file, ...at } = await open();
		await at.edit('1', 'mine');
		file.changeRemotely(await at.remote('3', 'theirs'));
		const { storage } = file.opened;
		const store = storage.save;
		storage.save = async (bytes, meta) => {
			const result = await store(bytes, meta);
			await at.edit('2', 'later');
			return result;
		};
		await at.save(() => expect(at.notice()).not.toBeNull());
		storage.save = store;
		expect(at.read()).toEqual(['mine', 'later', 'three']);
		expect(at.dirty()).toBe(true);
		await at.save(() => expect(at.dirty()).toBe(false));
		expect(at.read()).toEqual(['mine', 'later', 'theirs']);
	});

	it('asks for a version where both changed the same shape', async () => {
		const { file, ...at } = await open();
		await at.edit('2', 'mine');
		file.changeRemotely(await at.remote('2', 'theirs'));
		const saving = at.save(() => expect(at.dirty()).toBe(false));
		(await conflictDialog(at.root)).choose('theirs');
		await saving;
		expect(at.errors).toEqual([]);
		expect(at.read()).toEqual(['one', 'theirs', 'three']);
	});

	it('leaves everything as it was when the user keeps editing', async () => {
		const { file, ...at } = await open();
		await at.edit('2', 'mine');
		const remote = await at.remote('2', 'theirs');
		file.changeRemotely(remote);
		void at.save(() => {});
		(await conflictDialog(at.root)).click('.cancel');
		await vi.waitFor(() => expect(at.asking()).toBe(false));
		expect(at.errors).toEqual([]);
		expect(at.read()).toEqual(['one', 'mine', 'three']);
		expect(at.dirty()).toBe(true);
		expect(file.stored()).toEqual(remote);
	});

	it('goes on in the copy, or in the latest version', async () => {
		const first = await open();
		await first.edit('2', 'mine');
		first.file.changeRemotely(await first.remote('2', 'theirs'));
		let saving = first.save(() => expect(first.dirty()).toBe(false));
		(await conflictDialog(first.root)).click('[data-action="copy"]');
		await saving;
		expect(first.file.copies.map(({ name }) => name)).toEqual(['Plan (copy).vsdx']);
		expect(first.element.fileName).toBe('Plan (copy).vsdx');

		const second = await open();
		await second.edit('2', 'mine');
		second.file.changeRemotely(await second.remote('2', 'theirs'));
		saving = second.save(() => expect(second.dirty()).toBe(false));
		(await conflictDialog(second.root)).click('[data-action="latest"]');
		await saving;
		expect(second.read()).toEqual(['one', 'theirs', 'three']);
		await second.edit('1', 'again');
		await second.save(() => expect(second.dirty()).toBe(false));
		expect(await texts(second.file.stored())).toEqual(['again', 'theirs', 'three']);
	});
});
