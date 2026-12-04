// Work budget (docs/project/performance-budgets.md): how often loading and saving a Word document copies
// its whole model. Each copy costs time and memory in proportion to the document.
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { DocumentModel } from './model';
import { loadDocx } from './parse';
import { docx, p } from './test-support/compare-docs';
import { Checker } from './validate-issues';

afterEach(() => vi.restoreAllMocks());

/** Calls of `structuredClone` on a whole document model while `run` runs (the load base is a plain copy). */
async function modelCopies(run: () => Promise<unknown>): Promise<number> {
	const clone = vi.spyOn(globalThis, 'structuredClone');
	try {
		await run();
		return clone.mock.calls.filter(([value]) => Array.isArray((value as DocumentModel)?.blocks))
			.length;
	} finally {
		clone.mockRestore();
	}
}

describe('docx load and save work', () => {
	it('never structured-clones the whole model to load, save it or save an edited copy', async () => {
		const body = Array.from({ length: 50 }, (_, index) => p(`Paragraph ${index}`)).join('');
		const bytes = await docx(body);
		let loaded!: Awaited<ReturnType<typeof loadDocx>>;
		expect(await modelCopies(async () => (loaded = await loadDocx(bytes)))).toBe(0);
		expect(await modelCopies(() => loaded.save())).toBe(0);
		const edited: DocumentModel = { ...loaded.model, blocks: loaded.model.blocks.slice(1) };
		let saved!: Uint8Array;
		expect(await modelCopies(async () => (saved = await loaded.save(edited)))).toBe(0);
		// The work was done: the save wrote the edit.
		const reloaded = await loadDocx(saved);
		expect(reloaded.model.blocks).toHaveLength(49);
	});

	it('checks the edited body blocks while reusing earlier checks of source blocks', async () => {
		const body = Array.from({ length: 50 }, (_, index) => p(`Paragraph ${index}`)).join('');
		const loaded = await loadDocx(await docx(body));
		const edit = { ...loaded.model, blocks: loaded.model.blocks.slice() };
		const run = { text: 'First edit', fontSize: 12 };
		edit.blocks[0] = { type: 'paragraph', id: 'p0', runs: [run] };
		const checks = vi.spyOn(Checker.prototype, 'check');
		await loaded.save(edit);
		const first = checks.mock.calls.length;
		checks.mockClear();
		run.text = 'Second edit';
		const second = await loadDocx(await loaded.save(edit));
		expect(second.model.blocks[0]).toMatchObject({ runs: [{ text: 'Second edit' }] });
		expect(checks.mock.calls.length * 4).toBeLessThan(first);
		run.fontSize = -1;
		await expect(loaded.save(edit)).rejects.toMatchObject({
			issues: expect.arrayContaining([
				expect.objectContaining({ path: 'blocks[0].runs[0]', field: 'fontSize' }),
			]),
		});
	});
});
