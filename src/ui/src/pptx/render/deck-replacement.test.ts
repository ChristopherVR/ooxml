// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';

import { takeAutosaveRecovery } from './autosave-recovery';
import { getAcknowledgedAutosaveRecoveryTimestamp } from './autosave-recovery-acknowledgement';
import { createSaveProgressController } from './controller/save-progress-controller';
import { createDeckReplacement } from './deck-replacement';

const question = () => document.querySelector('office-ui-message-dialog');
const answer = (button: 'cancel' | 'confirm') =>
	question()!.shadowRoot!.querySelector<HTMLButtonElement>(`button.${button}`)!.click();
const text = () => question()!.shadowRoot!.querySelector('.message')?.textContent;

afterEach(() => document.body.replaceChildren());

function setup(dirty = false) {
	const deck = { dirty };
	const saves = createSaveProgressController();
	const onError = vi.fn();
	const replacement = createDeckReplacement({
		isDirty: () => deck.dirty,
		saves,
		dialog: () => ({ t: (key) => key }),
		onError,
	});
	const read = vi.fn(async (): Promise<string | null> => 'file');
	const load = vi.fn();
	const swap = vi.fn();
	const create = (opensAsFile: boolean, undoable: boolean) =>
		replacement.create({
			templateId: 'blank',
			opensAsFile: () => opensAsFile,
			undoable,
			swap,
			load,
		});
	return { deck, saves, onError, replacement, read, load, swap, create };
}

describe('File > Open', () => {
	it('opens the picker in the task of the click when nothing changed', async () => {
		const { replacement, read, load } = setup();
		const done = replacement.open({ read, load });
		expect(read).toHaveBeenCalledOnce();
		await done;
		expect(load).toHaveBeenCalledExactlyOnceWith('file');
		expect(question()).toBeNull();
	});

	it('loads a file at hand in the same task', () => {
		const { replacement, load } = setup();
		void replacement.open({ read: () => 'cloud', load });
		expect(load).toHaveBeenCalledExactlyOnceWith('cloud');
	});

	it('waits for a promise that is not the global one, as under zone.js', async () => {
		const { replacement, load } = setup();
		const read = () => {
			const file = Promise.resolve('file');
			return { then: file.then.bind(file) } as Promise<string>;
		};
		await replacement.open({ read, load });
		expect(load).toHaveBeenCalledExactlyOnceWith('file');
	});

	it('asks once about unsaved changes, and shows no picker after a no', async () => {
		const { replacement, read, load } = setup(true);
		const kept = replacement.open({ read, load });
		await replacement.open({ read, load });
		expect(document.querySelectorAll('office-ui-message-dialog')).toHaveLength(1);
		expect(text()).toBe('pptx.dialog.discardForOpen');
		answer('cancel');
		await kept;
		expect(question()).toBeNull();
		expect(read).not.toHaveBeenCalled();
		const replaced = replacement.open({ read, load });
		answer('confirm');
		await replaced;
		expect(load).toHaveBeenCalledOnce();
	});

	it('asks while a save runs and after it failed, until another document loads', async () => {
		const { saves, replacement, read, load } = setup();
		let fail: (error: Error) => void = () => undefined;
		const save = saves.track(() => new Promise<void>((_resolve, reject) => (fail = reject)));
		const during = replacement.open({ read, load });
		answer('cancel');
		await during;
		fail(new Error('offline'));
		await expect(save).rejects.toThrow('offline');
		const after = replacement.open({ read, load });
		answer('cancel');
		await after;
		expect(read).not.toHaveBeenCalled();
		replacement.loadStarted();
		await replacement.open({ read, load });
		expect(load).toHaveBeenCalledOnce();
	});

	it('does not count a save dialog the user closed, or an earlier failure, as unsaved', async () => {
		const { saves } = setup();
		await saves.track(() => Promise.reject(new Error('offline'))).catch(() => undefined);
		expect(saves.unsettled()).toBe(true);
		await saves.track(async () => undefined);
		expect(saves.unsettled()).toBe(false);
		const closed = Object.assign(new Error('closed'), { name: 'AbortError' });
		await saves.track(() => Promise.reject(closed)).catch(() => undefined);
		expect(saves.unsettled()).toBe(false);
	});

	it('drops the answer when the host loaded another document meanwhile', async () => {
		const { replacement, read, load } = setup(true);
		const done = replacement.open({ read, load });
		replacement.loadStarted();
		answer('confirm');
		await done;
		expect(read).not.toHaveBeenCalled();
	});

	it('does nothing when nothing was picked, and reports a file it cannot read', async () => {
		const { replacement, load, onError } = setup();
		await replacement.open({ read: async () => null, load });
		expect(onError).not.toHaveBeenCalled();
		const error = new Error('gone');
		await replacement.open({ read: () => Promise.reject(error), load });
		expect(onError).toHaveBeenCalledExactlyOnceWith('pptx.viewer.loadError', error);
		expect(load).not.toHaveBeenCalled();
	});
});

describe('the deck this tab reopens after a refresh', () => {
	const remember = () => vi.fn(() => ({ fileName: 'picked.pptx', data: new Uint8Array([1]) }));

	it('remembers a picked presentation when it opens for editing without announcing the whole deck', async () => {
		const { replacement, read } = setup();
		const remembered = remember();
		await replacement.open({ read, load: replacement.loadStarted, remember: remembered });
		replacement.editable();
		expect(remembered).toHaveBeenCalledExactlyOnceWith('file');
		replacement.loaded();
		expect(remembered).toHaveBeenCalledOnce();
	});

	it('is remembered once the presentation asked for has loaded', async () => {
		const { replacement, read } = setup();
		const remembered = remember();
		// Some bindings start the load inside `load`, others after it.
		await replacement.open({ read, load: replacement.loadStarted, remember: remembered });
		expect(remembered).not.toHaveBeenCalled();
		replacement.loaded();
		replacement.loaded();
		expect(remembered).toHaveBeenCalledExactlyOnceWith('file');
	});

	it('does not copy a host-owned opening into the local session, even when it finishes', async () => {
		const { replacement, read } = setup();
		const remembered = remember();
		await replacement.open({ read, load: replacement.loadStarted, remember: remembered });
		replacement.editable(false);
		replacement.loaded();
		expect(remembered).not.toHaveBeenCalled();
	});

	it('is not one that was dropped, or whose load failed', async () => {
		const { deck, replacement, read, load } = setup();
		const dropped = remember();
		const done = replacement.open({ read, load, remember: dropped });
		replacement.loadStarted();
		await done;
		replacement.loaded();
		expect(load).not.toHaveBeenCalled();

		const failed = remember();
		await replacement.open({ read, load, remember: failed });
		replacement.loadStarted();
		// No `loaded`: that load ended in an error, and the host loads something else.
		replacement.loadStarted();
		replacement.loaded();

		deck.dirty = true;
		const refused = replacement.open({ read, load, remember: failed });
		answer('cancel');
		await refused;
		replacement.loaded();
		expect(dropped).not.toHaveBeenCalled();
		expect(failed).not.toHaveBeenCalled();
	});
});

describe('Version History', () => {
	const version = { key: 'deck.pptx', timestamp: 5, data: new Uint8Array([1]) };

	it('asks before a version replaces changes, and keeps a refused one on offer', async () => {
		const { replacement, load } = setup(true);
		const refused = replacement.restoreVersion(takeAutosaveRecovery(version), load);
		expect(getAcknowledgedAutosaveRecoveryTimestamp(version.key)).toBe(5);
		answer('cancel');
		await refused;
		expect(load).not.toHaveBeenCalled();
		expect(getAcknowledgedAutosaveRecoveryTimestamp(version.key)).toBeUndefined();

		const bytes = takeAutosaveRecovery(version);
		const restored = replacement.restoreVersion(bytes, load);
		answer('confirm');
		await restored;
		expect(load).toHaveBeenCalledExactlyOnceWith(bytes);
		expect(getAcknowledgedAutosaveRecoveryTimestamp(version.key)).toBe(5);
	});
});

describe('File > New', () => {
	it('swaps the slides at once, without a question, where Undo brings them back', () => {
		const { create, swap } = setup(true);
		void create(false, true);
		expect(swap).toHaveBeenCalledOnce();
		expect(question()).toBeNull();
	});

	it('asks first where the swap ends the undo history', async () => {
		const { create, swap } = setup(true);
		const kept = create(false, false);
		expect(text()).toBe('pptx.dialog.discardForNew');
		answer('cancel');
		await kept;
		expect(swap).not.toHaveBeenCalled();
		const replaced = create(false, false);
		answer('confirm');
		await replaced;
		expect(swap).toHaveBeenCalledOnce();
	});

	it('asks for an edited deck that is not whole, then opens a file', async () => {
		const { create, load, swap } = setup(true);
		const done = create(true, true);
		answer('confirm');
		await done;
		expect(load).toHaveBeenCalledExactlyOnceWith(expect.any(Uint8Array));
		expect(swap).not.toHaveBeenCalled();
	});

	it('asks about edits made while the new presentation was built', async () => {
		const { create, deck, load } = setup();
		const done = create(true, true);
		deck.dirty = true;
		await vi.waitFor(() => expect(question()).not.toBeNull());
		answer('cancel');
		await done;
		expect(load).not.toHaveBeenCalled();
	});

	it('never lands on a presentation opened after the click', async () => {
		const { create, replacement, load } = setup();
		const done = create(true, true);
		replacement.loadStarted();
		await done;
		expect(load).not.toHaveBeenCalled();
	});
});
