// @vitest-environment jsdom
// Which file live changes save into while drawings come and go: never one that the drawing is not.
import { type Mock, describe, expect, it } from 'vitest';
import { createVsdx, parseVsdx } from 'ooxml-core/visio';
import { sharedFile } from '../files/__fixtures__/shared-file';
import {
	box,
	change,
	holdClock,
	mount,
	pause,
	shown,
	texts,
	until,
	write,
} from './__fixtures__/live-viewer';

holdClock();

/** Long enough for an edit to be saved by itself. */
const LONG_MS = 5_000;
const drawing = async (text: string) => change(await createVsdx(), box('1', text));

async function setup() {
	const viewer = mount();
	const { element, controller } = viewer;
	const first = sharedFile('First.vsdx', 'vsdx', await drawing('first'), { isLive: true });
	const next = sharedFile('Next.vsdx', 'vsdx', await drawing('next'), { isLive: true });
	const { parser } = controller as unknown as { parser: Mock<typeof parseVsdx> };
	return {
		element,
		controller,
		root: element.shadowRoot!,
		first,
		next,
		edit: (text: string) => controller.applyEdits([write('1', text)]),
		read: () => shown(element.document),
		dirty: () => controller.state.edit.dirty,
		/** The next drawing is read once `go` runs, and cannot be read if it gets an error. */
		slowly() {
			let go!: (error?: Error) => void;
			const gate = new Promise<void>((resolve, reject) => {
				go = (error) => (error ? reject(error) : resolve());
			});
			parser.mockImplementationOnce(async (bytes) => {
				await gate;
				return parseVsdx(bytes);
			});
			return (error?: Error) => go(error);
		},
	};
}
type Viewer = Awaited<ReturnType<typeof setup>>;

/** The two ways a stored file gets into the viewer. */
const ways: Record<string, (at: Viewer, file: Viewer['first']) => Promise<void>> = {
	'File > Open': ({ element }, { opened }) => element.openCloudFile(opened),
	'a storage that the host sets first': ({ element }, { opened }) => {
		element.storage = opened.storage;
		return element.load(new File([new Uint8Array(opened.bytes)], opened.fileName));
	},
};

describe.each(Object.entries(ways))('another file through %s', (_name, open) => {
	/** The first file is open and has an edit that is not saved yet when the next one begins to load. */
	async function leave() {
		const at = await setup();
		await open(at, at.first);
		await until(() => expect(at.first.followers()).toBe(1));
		await at.edit('unsaved');
		const finish = at.slowly();
		const loading = open(at, at.next);
		loading.catch(() => {});
		// The old drawing is still there, and refuses edits.
		expect(at.read()).toEqual(['unsaved']);
		await expect(at.edit('meanwhile')).rejects.toThrow();
		await pause(LONG_MS);
		expect(at.read()).toEqual(['unsaved']);
		expect([at.first.saves(), at.next.saves()]).toEqual([0, 0]);
		return { ...at, finish, loading };
	}

	it('gets nothing of the drawing that was open, and is followed once it is', async () => {
		const at = await leave();
		at.finish();
		await at.loading;
		await until(() => expect(at.next.followers()).toBe(1));
		await pause(LONG_MS);
		expect(at.next.saves()).toBe(0);
		expect(at.first.followers()).toBe(0);
		await at.edit('mine');
		await until(() => expect(at.dirty()).toBe(false));
		expect(await texts(at.next.stored())).toEqual(['mine']);
		expect(await texts(at.first.stored())).toEqual(['first']);
	});

	it('gets nothing of the drawing that stays open because it cannot be read', async () => {
		const at = await leave();
		at.finish(new Error('Not a drawing.'));
		await expect(at.loading).rejects.toThrow('Not a drawing.');
		await pause(LONG_MS);
		expect(at.read()).toEqual(['unsaved']);
		expect(at.element.fileName).toBe('First.vsdx');
		expect(at.next.saves()).toBe(0);
		expect(await texts(at.next.stored())).toEqual(['next']);
	});

	it('gets nothing when the viewer leaves the page before it is read', async () => {
		const at = await leave();
		const parent = at.element.parentElement!;
		at.element.remove();
		parent.append(at.element);
		at.finish();
		await at.loading;
		await pause(LONG_MS);
		expect(at.read()).toEqual(['unsaved']);
		expect(at.element.fileName).toBe('First.vsdx');
		expect(at.next.saves()).toBe(0);
	});
});

it('goes on with the open file when another one cannot be read', async () => {
	const at = await setup();
	await at.element.openCloudFile({ ...at.first.opened });
	await until(() => expect(at.first.followers()).toBe(1));
	await at.edit('mine');
	const finish = at.slowly();
	const loading = at.element.openCloudFile(at.next.opened);
	finish(new Error('Not a drawing.'));
	await expect(loading).rejects.toThrow('Not a drawing.');
	await until(() => expect(at.dirty()).toBe(false));
	expect(await texts(at.first.stored())).toEqual(['mine']);
	at.first.changeRemotely(await change(at.first.stored(), box('2', 'theirs')));
	await until(() => expect(at.read()).toEqual(['mine', 'theirs']));
	expect([at.first.followers(), at.next.followers(), at.next.saves()]).toEqual([1, 0, 0]);
});

it('keeps a file read-only when another one cannot be read', async () => {
	const at = await setup();
	await at.element.openCloudFile({ ...at.first.opened, canEdit: false });
	const finish = at.slowly();
	const loading = at.element.openCloudFile(at.next.opened);
	finish(new Error('Not a drawing.'));
	await expect(loading).rejects.toThrow('Not a drawing.');
	expect(at.controller.canEdit).toBe(false);
});

describe('a drawing that is not in the storage of the host', () => {
	const others: Record<string, (at: Viewer) => Promise<unknown>> = {
		'picked on this device': async ({ root }) => {
			const input = root.querySelector<HTMLInputElement>('.backstage-file-input')!;
			const file = new File([new Uint8Array(await drawing('picked'))], 'Picked.vsdx');
			Object.defineProperty(input, 'files', { configurable: true, value: [file] });
			input.dispatchEvent(new Event('change'));
		},
		'that is new': ({ element }) => element.createBlankDrawing(),
		'from a template': ({ element }) => element.createFromTemplate('basic-flowchart'),
	};
	it.each(Object.entries(others))('%s is not followed before it is saved', async (_name, open) => {
		const at = await setup();
		at.element.storage = at.first.opened.storage;
		await at.element.load(new File([new Uint8Array(at.first.opened.bytes)], 'First.vsdx'));
		await until(() => expect(at.first.followers()).toBe(1));
		const source = at.controller.sourceGeneration;
		await open(at);
		await until(() => expect(at.controller.sourceGeneration).toBe(source + 1));
		expect(at.first.followers()).toBe(0);
		await at.controller.applyEdits([box('77', 'mine')]);
		// Also not when the host gives the same storage again.
		at.element.storage = { ...at.first.opened.storage };
		await pause(LONG_MS);
		expect([at.first.followers(), at.first.saves()]).toEqual([0, 0]);
		expect(at.dirty()).toBe(true);
		expect(await texts(at.first.stored())).toEqual(['first']);

		// The user puts it there.
		at.root.querySelector<HTMLButtonElement>('[data-backstage-action="download"]')!.click();
		await until(() => expect(at.first.followers()).toBe(1));
		expect(await texts(at.first.stored())).toContain('mine');
	});
});
