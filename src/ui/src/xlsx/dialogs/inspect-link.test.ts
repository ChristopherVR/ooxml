import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it, vi } from 'vitest';
import { createWorkbook, saveXlsx } from 'ooxml-core/xlsx';
import { externalLinksOf } from 'ooxml-core/xlsx/links';
import { loadWorkbook } from 'ooxml-core/xlsx/load';
import { createTestContext } from '../grid/test-context';
import { inspectLink } from './inspect-link';

const FIXTURE = path.join(
	import.meta.dirname,
	'../../../../core/xlsx/__fixtures__/excel-external-links.xlsx',
);

/** The fixture links to srcA.xlsx (sheet Data); the host answers with a workbook of `sheets`. */
async function open(sheets?: string[]) {
	const workbook = await loadWorkbook(new Uint8Array(readFileSync(FIXTURE)), {
		fileName: 'links.xlsx',
	});
	const ctx = createTestContext(workbook);
	const bytes = sheets && (await saveXlsx(createWorkbook({ sheets })));
	const resolve = vi.fn(async () => (bytes ? { bytes, name: 'srcA.xlsx' } : undefined));
	ctx.dataSources = () => ({ linkedWorkbooks: { resolve } });
	const link = externalLinksOf(workbook)[0]!;
	const check = (current = () => true) => inspectLink(ctx, workbook, 0, link, false, current);
	return { workbook, link, resolve, check };
}

describe('Edit Links > Check Status', () => {
	it('asks the host once for the linked file and leaves the link unchanged', async () => {
		const { workbook, link, resolve, check } = await open(['Data']);
		expect(await check()).toBe('Source available.');
		expect(resolve).toHaveBeenCalledTimes(1);
		expect(resolve).toHaveBeenCalledWith(
			expect.objectContaining({ target: link.target, index: 0, purpose: 'values' }),
		);
		expect(externalLinksOf(workbook)[0]).toBe(link);
	});

	it('names the sheets the linked file no longer has', async () => {
		const { check } = await open(['Other']);
		expect(await check()).toBe('Missing sheets in srcA.xlsx: Data');
	});

	it('says when the host cannot reach the file, and nothing once the dialog moved on', async () => {
		const { check } = await open();
		expect(await check()).toBe('Error: the source could not be found.');
		expect(await check(() => false)).toBeUndefined();
	});
});
