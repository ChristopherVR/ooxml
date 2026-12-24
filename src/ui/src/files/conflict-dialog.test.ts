import type { MergeOverlap, StorageConflict } from 'ooxml-core/embedding';
import type { OfficeUiSaveConflict, SaveConflictRequest } from './conflict-dialog';
import { askSaveConflict } from './conflict-resolution';
import { englishConflictText, loadConflictText } from './conflict-text';
import { nextUnresolved } from './conflict-overlaps';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const bytes = (...values: number[]) => new Uint8Array(values);
const overlap = (id: string, changes: Partial<MergeOverlap> = {}): MergeOverlap => ({
	id,
	part: 'word/document.xml',
	kind: 'edited',
	where: 'Paragraph 12',
	place: [{ kind: 'paragraph', number: 12 }],
	base: { text: 'before' },
	mine: { text: 'my text' },
	theirs: { text: 'their text' },
	...changes,
});
const conflict = (overlaps?: MergeOverlap[]): StorageConflict => ({
	base: { file: { name: 'Report.docx', kind: 'docx' }, bytes: bytes(1) },
	local: bytes(2),
	remote: { file: { name: 'Report.docx', kind: 'docx' }, bytes: bytes(3) },
	issues: ['merge-failed'],
	...(overlaps ? { overlaps } : {}),
});
const request = (changes: Partial<SaveConflictRequest> = {}): SaveConflictRequest => ({
	conflict: conflict([overlap('one'), overlap('two')]),
	fileName: 'Report.docx',
	mine: bytes(2),
	canCopy: true,
	canReload: true,
	...changes,
});

function show(changes?: Partial<SaveConflictRequest>, text = englishConflictText) {
	const answer = askSaveConflict(request(changes), text);
	const dialog = document.querySelector('office-ui-save-conflict') as OfficeUiSaveConflict;
	const root = dialog.shadowRoot!;
	const all = (selector: string) => [...root.querySelectorAll<HTMLElement>(selector)];
	const one = <T extends HTMLElement = HTMLButtonElement>(selector: string) =>
		root.querySelector<T>(selector);
	const press = (key: string) =>
		(root.activeElement ?? dialog).dispatchEvent(
			new KeyboardEvent('keydown', { key, bubbles: true, composed: true, cancelable: true }),
		);
	return { answer, dialog, root, all, one, press };
}
const pick = (input: HTMLElement | undefined) => (input as HTMLInputElement).click();
const tick = () => new Promise((resolve) => setTimeout(resolve, 0));

describe('the save conflict dialog', () => {
	it('offers its actions in order, the choice for each change first', async () => {
		const { all, one, answer, root } = show();
		expect(all('[data-action]').map((item) => item.dataset.action)).toEqual([
			'choose',
			'copy',
			'latest',
		]);
		expect(all('[data-download]').map((item) => item.textContent)).toEqual([
			'My version',
			'Latest version',
			'All versions (.zip)',
		]);
		const box = one<HTMLElement>('dialog')!;
		expect(root.getElementById(box.getAttribute('aria-labelledby')!)?.textContent).toBe(
			'Resolve conflicts',
		);
		expect(root.getElementById(box.getAttribute('aria-describedby')!)?.textContent).toContain(
			'Report.docx',
		);
		await tick();
		expect(root.activeElement).toBe(one('[data-action="choose"]'));
		one('[data-action="copy"]')!.click();
		expect(await answer).toEqual({ action: 'copy' });
	});

	it('leaves out what cannot be done', () => {
		const other = conflict();
		other.remote.file = { name: 'Report.docx', kind: 'xlsx' };
		const { all, root } = show({ conflict: other, canCopy: true });
		expect(all('[data-action]').map((item) => item.dataset.action)).toEqual(['copy']);
		expect(root.textContent).toContain('different format');
	});

	it('keeps editing on Escape and ignores Enter and the backdrop', async () => {
		const { answer, press, one, dialog } = show({ conflict: conflict() });
		await tick();
		one<HTMLElement>('h2')!.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }),
		);
		one<HTMLElement>('dialog')!.click();
		expect(dialog.isConnected).toBe(true);
		press('Escape');
		expect(await answer).toEqual({ action: 'cancel' });
	});

	it('answers with a version for every change once all have one', async () => {
		const { one, all, answer, root } = show();
		one('[data-action="choose"]')!.click();
		expect(root.activeElement).toBe(one('h2'));
		expect(all('fieldset')).toHaveLength(2);
		expect(all('legend')[0]!.textContent).toBe('Paragraph 12');
		expect(all('input:checked')).toHaveLength(0);
		expect(one('[data-apply]')!.disabled).toBe(true);
		pick(all('input[value="mine"]')[0]);
		expect(one<HTMLElement>('[role="status"]')!.textContent).toBe('1 of 2 resolved');
		pick(all('input[value="theirs"]')[1]);
		one('[data-apply]')!.click();
		expect(await answer).toEqual({ action: 'choose', choices: { one: 'mine', two: 'theirs' } });
	});

	it('fills in only the remaining changes, and can clear them all', async () => {
		const { one, all, answer } = show();
		one('[data-action="choose"]')!.click();
		pick(all('input[value="mine"]')[0]);
		one('[data-rest="theirs"]')!.click();
		expect(all('input:checked').map((input) => (input as HTMLInputElement).value)).toEqual([
			'mine',
			'theirs',
		]);
		one('[data-clear]')!.click();
		expect(all('input:checked')).toHaveLength(0);
		one('[data-rest="mine"]')!.click();
		one('[data-apply]')!.click();
		expect(await answer).toEqual({ action: 'choose', choices: { one: 'mine', two: 'mine' } });
	});

	it('goes back from the list with Escape and keeps the choices', () => {
		const { one, all, press, root } = show();
		one('[data-action="choose"]')!.click();
		pick(all('input[value="mine"]')[1]);
		press('Escape');
		expect(root.activeElement).toBe(one('[data-action="choose"]'));
		one('[data-action="choose"]')!.click();
		expect(all('input:checked')).toHaveLength(1);
	});

	it('walks through the changes that still need a choice', () => {
		const overlaps = ['a', 'b', 'c'].map((id) => overlap(id));
		expect(nextUnresolved(overlaps, {}, -1)).toBe(0);
		expect(nextUnresolved(overlaps, { b: 'mine' }, 0)).toBe(2);
		expect(nextUnresolved(overlaps, { b: 'mine' }, 2)).toBe(0);
		expect(nextUnresolved(overlaps, { a: 'mine', b: 'mine', c: 'mine' }, 0)).toBe(-1);
		const { one, all, root } = show({ conflict: conflict(overlaps) });
		one('[data-action="choose"]')!.click();
		pick(all('input[value="mine"]')[0]);
		one('[data-next]')!.click();
		expect(root.activeElement).toBe(all('[data-overlap="1"] input')[0]);
		one('[data-next]')!.click();
		expect(root.activeElement).toBe(all('[data-overlap="2"] input')[0]);
		one('[data-next]')!.click();
		expect(root.activeElement).toBe(all('[data-overlap="1"] input')[0]);
	});

	it('opens the list again with the choices that still apply, and says why', () => {
		const { one, all } = show({
			choices: { one: 'theirs', gone: 'mine' },
			problem: { key: 'again' },
		});
		expect(one<HTMLElement>('[role="alert"]')!.textContent).toContain('has changed again');
		expect(all('input:checked').map((input) => (input as HTMLInputElement).value)).toEqual([
			'theirs',
		]);
	});

	it('offers only whole versions once choices could not be combined', () => {
		const { one, all } = show({ choices: { one: 'mine' }, problem: { key: 'failed' } });
		expect(one<HTMLElement>('[role="alert"]')!.textContent).toContain('could not be combined');
		expect(all('[data-action]').map((item) => item.dataset.action)).toEqual(['copy', 'latest']);
	});

	it('shows document content as text, and says what it cannot show', () => {
		const { one, root } = show({
			conflict: conflict([
				overlap('one', {
					place: [{ kind: 'shape', name: '<img src=x>' }],
					kind: 'removed',
					mine: { text: '<script>1</script>\uFFFC', details: ['a: "<b>"'], truncated: true },
					theirs: null,
				}),
			]),
		});
		one('[data-action="choose"]')!.click();
		expect(root.querySelector('img, script, b')).toBeNull();
		expect(one<HTMLElement>('legend')!.textContent).toBe('<img src=x>');
		for (const text of ['[object]', 'Not everything is shown', 'Not there', 'removed this; you'])
			expect(root.textContent).toContain(text);
	});

	it('lists 500 changes', () => {
		const overlaps = Array.from({ length: 500 }, (_, at) => overlap(`id${at}`));
		const { one, all } = show({ conflict: conflict(overlaps) });
		one('[data-action="choose"]')!.click();
		expect(all('fieldset')).toHaveLength(500);
		expect(new Set(all('input').map((input) => (input as HTMLInputElement).name)).size).toBe(500);
		one('[data-rest="mine"]')!.click();
		expect(one('[data-apply]')!.disabled).toBe(false);
	});

	it('downloads versions without closing, and reports a failed one', async () => {
		const names: string[] = [];
		vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (
			this: HTMLAnchorElement,
		) {
			names.push(this.download);
		});
		const { one, dialog } = show();
		one('[data-download="mine"]')!.click();
		one('[data-download="latest"]')!.click();
		one('[data-download="all"]')!.click();
		await vi.waitFor(() => expect(names).toHaveLength(3));
		expect(names).toEqual(['Report.docx', 'Report (Latest version).docx', 'Report (recovery).zip']);
		vi.spyOn(URL, 'createObjectURL').mockImplementation(() => {
			throw new Error('no space');
		});
		one('[data-download="mine"]')!.click();
		expect(one<HTMLElement>('[role="alert"]')!.textContent).toContain('could not be started');
		expect(dialog.isConnected).toBe(true);
	});

	it('explains why in its details, also when the versions cannot be compared', async () => {
		const { one } = show();
		const details = one('.disclosure')!;
		expect(details.getAttribute('aria-expanded')).toBe('false');
		details.click();
		expect(details.getAttribute('aria-expanded')).toBe('true');
		const body = one<HTMLElement>('.details > div')!;
		await vi.waitFor(() => expect(body.textContent).toContain('could not be compared'));
		expect(body.textContent).toContain('Combining the versions failed.');
	});

	it('speaks the language of the editor', async () => {
		const { one, all } = show({}, await loadConflictText('ja', 'OneDrive'));
		expect(one<HTMLElement>('.conflict')!.lang).toBe('ja');
		one('[data-action="choose"]')!.click();
		expect(all('legend')[0]!.textContent).toBe('段落 12');
		expect(one<HTMLElement>('h2')!.textContent).toBe('競合の解決');
	});
});
