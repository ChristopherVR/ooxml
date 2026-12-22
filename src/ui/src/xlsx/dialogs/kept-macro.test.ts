// @vitest-environment jsdom
import { createWorkbook } from 'ooxml-core/xlsx';
import { afterEach, expect, it } from 'vitest';
import { createTestContext } from '../commands/test-support';
import { showKeptMacro } from './kept-macro';

afterEach(() => document.body.replaceChildren());

it('names the macro, its linked workbook and why it does not run', async () => {
	const workbook = createWorkbook();
	workbook.externalLinks = [
		{ part: '', kind: 'workbook', target: 'Tools.xlsm', sheetNames: [], sheets: [] },
	];
	const ctx = createTestContext(workbook);
	void showKeptMacro(ctx, workbook, [{ name: 'Run', kind: 'workbook', link: 1 }]);
	await expect.poll(() => ctx.root.textContent).toContain('The macro Run is in another workbook.');
	expect(ctx.root.textContent).toContain('Linked workbook: Tools.xlsm');
});
