// @vitest-environment jsdom
// What every binding's Save does when its storage has a newer version of the presentation.
import type { CloudOpenedFile, DocumentStorage, StorageMerger } from 'ooxml-core/embedding';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { conflictDialog, sharedFile } from '../../files/__fixtures__/shared-file';
import { createSaveProgressController } from '../render/controller/save-progress-controller';
import { createCloudDocumentController, resolveCloudDocumentView } from '../render/cloud-open';
import { createDeckReplacement } from '../render/deck-replacement';
import { deliverPresentationResult, isSaveCancelled } from './presentation-save';

const encode = (text: string) => new TextEncoder().encode(text);
const decode = (bytes: Uint8Array) => new TextDecoder().decode(bytes);
/** Lines, of which only one side may have changed each. */
const mergeLines: StorageMerger = ({ base, local, remote, choices }) => {
	const [b, l, r] = [base.bytes, local, remote.bytes].map((bytes) => decode(bytes!).split('|'));
	const side = choices?.['1'];
	if (l![1] !== b![1] && r![1] !== b![1] && !side)
		return {
			status: 'unresolved',
			issues: ['line'],
			overlaps: [
				{
					id: '1',
					part: 'slide',
					kind: 'edited',
					where: 'Slide 2',
					place: [{ kind: 'slide', number: 2 }],
					mine: { text: l![1]! },
					theirs: { text: r![1]! },
				},
			],
		};
	const lines = b!.map((line, at) => (l![at] === line || side === 'theirs' ? r![at] : l![at]));
	return { status: 'merged', bytes: encode(lines.join('|')) };
};

let root: HTMLElement;
beforeEach(() => {
	root = document.body.appendChild(document.createElement('div'));
	root.innerHTML = '<div data-pptx-chrome="ribbon"></div><div data-pptx-chrome="body"></div>';
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
});
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

function setup() {
	const file = sharedFile('Deck.pptx', 'pptx', encode('one|two|three'));
	const { save, ...rest } = file.opened.storage;
	// The lines above are no presentation: use a merger that knows them.
	const storage: DocumentStorage = {
		...rest,
		save: (bytes, meta) => save(bytes, { ...meta, merge: mergeLines }),
	};
	const documents = createCloudDocumentController();
	documents.open({ ...file.opened, storage } satisfies CloudOpenedFile);
	const deck = { text: 'one|two|three', dirty: false, slide: 2, shared: false };
	const saves = createSaveProgressController();
	const replacement = createDeckReplacement({
		isDirty: () => deck.dirty,
		saves,
		dialog: () => ({ t: (key) => (key === 'pptx.common.languageTag' ? 'en' : key), host: root }),
		onError: vi.fn(),
		stored: {
			load: async (bytes) => {
				replacement.loadStarted();
				deck.text = decode(bytes);
				deck.dirty = false;
				deck.slide = 0;
				replacement.loaded();
			},
			slide: () => deck.slide,
			goTo: (index) => (deck.slide = index),
			isShared: () => deck.shared,
			documents,
		},
	});
	const saved = vi.fn(() => (deck.dirty = false));
	const view = () =>
		resolveCloudDocumentView(documents.getSnapshot().file, {
			storage: undefined,
			canEdit: true,
			fileName: undefined,
			filePath: undefined,
		});
	const edit = (text: string) => Object.assign(deck, { text, dirty: true });
	return {
		file,
		deck,
		documents,
		saved,
		view,
		edit,
		notice: () => root.querySelector('[data-save-notice]'),
		save(during?: () => void) {
			const text = deck.text;
			const { storage: opened, fileName } = view();
			const wrapped = saves.wrap(opened!);
			return deliverPresentationResult({
				storage: during
					? { ...wrapped, save: (...args) => wrapped.save(...args).finally(during) }
					: wrapped,
				bytes: encode(text),
				format: 'pptx',
				fileName: fileName!,
				sourceName: fileName,
				reason: 'save',
				open: { deck: replacement.saveStarted(), isEdited: () => deck.text !== text, saved },
			});
		},
	};
}

it('shows the edits of others at the same slide, saved', async () => {
	const { file, deck, saved, edit, save, notice } = setup();
	edit('mine|two|three');
	file.changeRemotely(encode('one|two|theirs'));
	expect(await save()).toMatchObject({ isCombined: true });
	expect(deck).toMatchObject({ text: 'mine|two|theirs', dirty: false, slide: 2 });
	expect(saved).toHaveBeenCalledExactlyOnceWith(encode('mine|two|theirs'));
	expect(notice()!.nextElementSibling).toBe(root.lastElementChild);
	edit('mine|two|agreed');
	await save();
	expect(decode(file.stored())).toBe('mine|two|agreed');
	expect(notice()).toBeNull();
});

/** File > Open > this device, with the user's leave, while the save is still on its way. */
const pick = ({ documents, deck }: ReturnType<typeof setup>) => {
	documents.clear();
	Object.assign(deck, { text: 'picked', dirty: false });
};
it.each([
	['a stored file', 'one|two|three', 'mine|two|three'],
	['a combined file', 'one|two|theirs', 'mine|two|theirs'],
])('says nothing of %s to a presentation opened since', async (_, remote, stored) => {
	const at = setup();
	at.edit('mine|two|three');
	at.file.changeRemotely(encode(remote));
	expect(await at.save(() => pick(at))).toMatchObject({ fileName: 'Deck.pptx' });
	expect(decode(at.file.stored())).toBe(stored);
	expect(at.deck).toMatchObject({ text: 'picked', slide: 2 });
	expect(at.documents.isPicked()).toBe(true);
	expect(at.saved).not.toHaveBeenCalled();
	expect(at.notice()).toBeNull();
});

it('never opens the latest version of a file in place of another', async () => {
	const at = setup();
	at.edit('one|mine|three');
	at.file.changeRemotely(encode('one|theirs|three'));
	const saving = at.save(() => pick(at)).catch((error: unknown) => error);
	const first = await conflictDialog(document);
	first.click('[data-action="latest"]');
	await vi.waitFor(async () => {
		const { root: again } = await conflictDialog(document);
		expect(again.querySelector('[role="alert"]')!.textContent).not.toBe('');
	});
	(await conflictDialog(document)).click('.cancel');
	expect(isSaveCancelled(await saving)).toBe(true);
	expect(at.deck.text).toBe('picked');
	expect(at.documents.isPicked()).toBe(true);
});

it('leaves the name of a cloud file opened since', async () => {
	const at = setup();
	at.edit('mine|two|three');
	const other = sharedFile('Other.pptx', 'pptx', encode('a|b|c'));
	await at.save(() => at.documents.open(other.opened));
	expect(at.view()).toMatchObject({ fileName: 'Other.pptx' });
	expect(at.view().storage).toBe(other.opened.storage);
	expect(at.saved).not.toHaveBeenCalled();
});

it.each([
	['a later edit', true, (at: ReturnType<typeof setup>) => at.edit('mine|later|three')],
	// What was saved is in the file, so nothing is unsaved until the text is applied.
	['text being typed', false, () => root.lastElementChild!.setAttribute('data-inline-editor', '')],
	['a room', false, (at: ReturnType<typeof setup>) => (at.deck.shared = true)],
])('leaves the presentation as it is after %s', async (_, dirty, during) => {
	const at = setup();
	at.edit('mine|two|three');
	at.file.changeRemotely(encode('one|two|theirs'));
	expect(await at.save(() => during(at))).toMatchObject({ isCombined: false });
	expect(at.deck.text).toMatch(/^mine\|.*\|three$/u);
	expect(at.deck.dirty).toBe(dirty);
	await vi.waitFor(() => expect(at.notice()).not.toBeNull());
});

it('asks, and stays unsaved when the user keeps editing', async () => {
	const { file, deck, saved, edit, save } = setup();
	edit('one|mine|three');
	file.changeRemotely(encode('one|theirs|three'));
	const cancelled = save().catch((error: unknown) => error);
	(await conflictDialog(document)).click('.cancel');
	expect(isSaveCancelled(await cancelled)).toBe(true);
	expect(deck).toMatchObject({ text: 'one|mine|three', dirty: true });
	expect(saved).not.toHaveBeenCalled();
	const saving = save();
	(await conflictDialog(document)).choose('mine');
	await saving;
	expect(decode(file.stored())).toBe('one|mine|three');
	expect(deck.dirty).toBe(false);
});

it('goes on in the copy, under its own name', async () => {
	const { file, deck, view, edit, save } = setup();
	const { filePath } = view();
	edit('one|mine|three');
	file.changeRemotely(encode('one|theirs|three'));
	const saving = save();
	(await conflictDialog(document)).click('[data-action="copy"]');
	await saving;
	expect(view().fileName).toBe('Deck (copy).pptx');
	expect(view().filePath).not.toBe(filePath);
	expect(deck.dirty).toBe(false);
	edit('one|mine|more');
	await save();
	expect(file.copies).toHaveLength(1);
	expect(decode(file.stored())).toBe('one|mine|more');
});

it('opens the latest version, still connected to the file', async () => {
	const { file, deck, saved, edit, save } = setup();
	edit('one|mine|three');
	file.changeRemotely(encode('one|theirs|three'));
	const saving = save();
	(await conflictDialog(document)).click('[data-action="latest"]');
	expect(await saving).toMatchObject({ isReopened: true });
	expect(saved).not.toHaveBeenCalled();
	expect(deck).toMatchObject({ text: 'one|theirs|three', dirty: false, slide: 2 });
	edit('again|theirs|three');
	await save();
	expect(decode(file.stored())).toBe('again|theirs|three');
});
