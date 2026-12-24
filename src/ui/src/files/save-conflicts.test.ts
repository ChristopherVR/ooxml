import {
	documentSaveMeta,
	StorageConflictError,
	type DocumentSaveMeta,
	type DocumentSaveResult,
	type DocumentStorage,
	type MergeOverlap,
	type StorageConflict,
} from 'ooxml-core/embedding';
import { askOfficeSaveConflict } from './ask-save-conflict';
import { isSaveCancelled, saveResolvingConflicts } from './save-conflicts';
import type { ConflictAwareSave } from './save-conflicts';

const bytes = (value: string) => new TextEncoder().encode(value);
const overlap = (id: string): MergeOverlap => ({
	id,
	part: 'word/document.xml',
	kind: 'edited',
	where: 'Paragraph 1',
	place: [{ kind: 'paragraph', number: 1 }],
	base: null,
	mine: { text: 'mine' },
	theirs: { text: 'theirs' },
});
const conflict = (ids: string[] = [], remote = 'theirs') => {
	const file = { name: 'Report.docx', kind: 'docx' };
	const value: StorageConflict = {
		base: { file, bytes: bytes('base') },
		local: bytes('mine'),
		remote: { file, bytes: bytes(remote) },
		...(ids.length ? { overlaps: ids.map(overlap) } : {}),
	};
	return new StorageConflictError(value);
};
const stored = (value: string) => ({
	bytes: bytes(value),
	fileName: 'Report.docx',
	shown: vi.fn(),
});

let downloads: string[] = [];
let ribbon: HTMLElement;
beforeEach(() => {
	ribbon = document.body.appendChild(document.createElement('div'));
	downloads = [];
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (
		this: HTMLAnchorElement,
	) {
		downloads.push(this.download);
	});
});
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

/** A save whose storage answers with `outcomes` in turn: an error to reject with, or a result. */
function setup(outcomes: (Error | DocumentSaveResult)[], more: Partial<ConflictAwareSave> = {}) {
	const metas: DocumentSaveMeta[] = [];
	const storage: DocumentStorage = {
		label: 'OneDrive',
		save: async (_bytes, meta) => {
			metas.push(meta);
			const outcome = outcomes.shift();
			if (outcome instanceof Error) throw outcome;
			return outcome;
		},
		reload: vi.fn(async () => stored('theirs')),
	};
	const save: ConflictAwareSave = {
		storage,
		bytes: bytes('mine'),
		meta: documentSaveMeta('Report.docx'),
		host: document.body,
		locale: () => 'en',
		isEdited: () => false,
		showCombined: vi.fn(async () => {}),
		openLatest: vi.fn(async () => {}),
		noticeAfter: () => ribbon,
		...more,
	};
	const result = saveResolvingConflicts(save);
	result.catch(() => {});
	return { save, storage, metas, result };
}

const seen = new WeakSet<Element>();
/** The next dialog that opens, by its shadow root. */
const dialog = () =>
	vi.waitFor(() => {
		const element = document.querySelector('office-ui-save-conflict');
		if (!element || seen.has(element)) throw new Error('No new dialog.');
		seen.add(element);
		return element.shadowRoot!;
	});
const click = (root: ShadowRoot, selector: string) =>
	root.querySelector<HTMLElement>(selector)!.click();
const chooseAll = async (side = 'mine') => {
	const root = await dialog();
	if (!root.querySelector('[data-apply]')) click(root, '[data-action="choose"]');
	click(root, `[data-rest="${side}"]`);
	click(root, '[data-apply]');
};
const notice = () =>
	ribbon.nextElementSibling?.querySelector('office-ui-message-bar')?.shadowRoot?.textContent;
const problem = (root: ShadowRoot) => root.querySelector('[role="alert"]')!.textContent;

describe('saving with conflicts', () => {
	it('asks nothing about a plain save or another failure', async () => {
		await expect(setup([{ fileName: 'Report.docx' }]).result).resolves.toEqual({
			fileName: 'Report.docx',
			keepOriginal: false,
		});
		const offline = new Error('offline');
		await expect(setup([offline]).result).rejects.toBe(offline);
		expect(document.querySelector('office-ui-save-conflict')).toBeNull();
	});

	it('rejects as cancelled when the user keeps editing', async () => {
		const { result, metas } = setup([conflict()]);
		click(await dialog(), '.cancel');
		const error = await result.catch((cause: unknown) => cause);
		expect(isSaveCancelled(error)).toBe(true);
		expect((error as Error).name).toBe('AbortError');
		expect(metas).toHaveLength(1);
	});

	it('saves again with the choices, adding those of a later question', async () => {
		const { result, metas } = setup([conflict(['a']), conflict(['b'], 'newer'), {}]);
		await chooseAll('mine');
		const second = await dialog();
		expect(problem(second)).toContain('OneDrive has changed again');
		click(second, '[data-rest="theirs"]');
		click(second, '[data-apply]');
		await expect(result).resolves.toMatchObject({ fileName: 'Report.docx' });
		expect(metas.map(({ choices }) => choices)).toEqual([
			undefined,
			{ a: 'mine' },
			{ a: 'mine', b: 'theirs' },
		]);
	});

	it('does not claim a new version when the same one needs more choices', async () => {
		const { result } = setup([conflict(['a']), conflict(['b'])]);
		await chooseAll();
		const second = await dialog();
		expect(problem(second)).toContain('also need a choice');
		click(second, '.cancel');
		click(second, '.cancel');
		await expect(result).rejects.toThrow('cancelled');
	});

	it('tells a host with its own session why its user is asked again', async () => {
		const choices = { one: 'mine' } as const;
		const next = conflict(['two']).conflict;
		const answer = askOfficeSaveConflict(
			{
				conflict: next,
				fileName: 'Report.docx',
				mine: bytes('mine'),
				choices,
				canCopy: true,
				canReload: true,
			},
			{ previous: conflict(['one'], 'older').conflict },
		);
		const dialog = await vi.waitFor(() => {
			const found = document.querySelector('office-ui-save-conflict');
			expect(found?.shadowRoot?.querySelector('[role="alert"]')?.textContent).toContain(
				'changed again',
			);
			return found!;
		});
		expect(dialog.shadowRoot?.querySelectorAll('[data-overlap]')).toHaveLength(1);
		dialog.remove();
		void answer;
	});

	it('stops asking for choices a storage does not use', async () => {
		const { result } = setup([conflict(['a']), conflict(['a'])]);
		await chooseAll();
		const second = await dialog();
		expect(problem(second)).toContain('could not be combined safely');
		expect(second.querySelector('[data-action="choose"]')).toBeNull();
		click(second, '.cancel');
		await expect(result).rejects.toThrow('cancelled');
	});

	it('keeps the choices when the save itself fails', async () => {
		const { result, metas } = setup([conflict(['a']), new Error('Sign in again.'), {}]);
		await chooseAll('theirs');
		const second = await dialog();
		expect(problem(second)).toBe(
			'The save failed. Your choices are kept, so you can try again. Sign in again.',
		);
		click(second, '[data-apply]');
		await result;
		expect(metas[2]!.choices).toEqual({ a: 'theirs' });
	});

	it('saves a copy, without choices, and asks again when that fails', async () => {
		const { result, metas } = setup([
			conflict(['a']),
			new Error('Read-only folder.'),
			{ fileName: 'Report (copy).docx' },
		]);
		click(await dialog(), '[data-action="copy"]');
		const second = await dialog();
		expect(problem(second)).toContain('Read-only folder.');
		click(second, '[data-action="copy"]');
		await expect(result).resolves.toEqual({
			fileName: 'Report (copy).docx',
			keepOriginal: false,
		});
		expect(metas[1]).toMatchObject({ reason: 'saveAs', fileName: 'Report (copy).docx' });
		expect(metas[1]!.choices).toBeUndefined();
	});

	it('downloads the edits before the latest version takes their place', async () => {
		const latest = stored('theirs');
		const { result, save, storage } = setup([conflict()]);
		storage.reload = async () => {
			expect(downloads).toEqual(['Report (My changes).docx']);
			return latest;
		};
		click(await dialog(), '[data-action="latest"]');
		await expect(result).resolves.toMatchObject({ isReopened: true });
		expect(save.openLatest).toHaveBeenCalledWith(latest);
		expect(latest.shown).toHaveBeenCalledOnce();
	});

	it('keeps the edits when the latest version does not open', async () => {
		const latest = stored('theirs');
		const { result, storage } = setup([conflict()], {
			openLatest: async () => {
				throw new Error('Unreadable.');
			},
		});
		storage.reload = async () => latest;
		click(await dialog(), '[data-action="latest"]');
		const second = await dialog();
		expect(problem(second)).toContain('still in the document. Unreadable.');
		expect(latest.shown).not.toHaveBeenCalled();
		click(second, '.cancel');
		await expect(result).rejects.toThrow('cancelled');
	});

	it('never discards edits made after the save started', async () => {
		const { result, save, storage } = setup([conflict()], { isEdited: () => true });
		click(await dialog(), '[data-action="latest"]');
		const second = await dialog();
		expect(problem(second)).toContain('after this save started');
		expect(storage.reload).not.toHaveBeenCalled();
		expect(save.openLatest).not.toHaveBeenCalled();
		click(second, '.cancel');
		await expect(result).rejects.toThrow('cancelled');
	});

	it('leaves out opening the latest for a storage that cannot read it', async () => {
		const save = vi.fn(async () => {
			throw conflict();
		});
		const { result } = setup([], { storage: { save } });
		const root = await dialog();
		expect(root.querySelector('[data-action="latest"]')).toBeNull();
		click(root, '.cancel');
		await expect(result).rejects.toThrow('cancelled');
	});

	describe('when the stored file has edits of others too', () => {
		it('shows it, and only then counts it as the open version', async () => {
			const combined = stored('both');
			const order: string[] = [];
			combined.shown.mockImplementation(() => order.push('shown'));
			const { result } = setup([{ stored: combined }], {
				showCombined: async () => void order.push('displayed'),
			});
			await expect(result).resolves.toMatchObject({ isCombined: true });
			expect(order).toEqual(['displayed', 'shown']);
			await vi.waitFor(() => expect(notice()).toContain('now shown'));
		});
		it('takes the message away with the next save', async () => {
			const first = setup([{ stored: stored('both') }]);
			await first.result;
			expect(ribbon.nextElementSibling).not.toBeNull();
			await setup([{}]).result;
			expect(ribbon.nextElementSibling).toBeNull();
		});
		it('leaves later edits alone', async () => {
			const combined = stored('both');
			const { result, save } = setup([{ stored: combined }], { isEdited: () => true });
			await expect(result).resolves.toMatchObject({ isCombined: false });
			expect(save.showCombined).not.toHaveBeenCalled();
			expect(combined.shown).not.toHaveBeenCalled();
			await vi.waitFor(() => expect(notice()).toContain('Save again'));
		});
		it('still counts as saved when the editor cannot show it', async () => {
			const combined = stored('both');
			const { result } = setup([{ stored: combined }], {
				showCombined: async () => {
					throw new Error('Shared in a room.');
				},
			});
			await expect(result).resolves.toMatchObject({ isCombined: false });
			expect(combined.shown).not.toHaveBeenCalled();
		});
	});
});
