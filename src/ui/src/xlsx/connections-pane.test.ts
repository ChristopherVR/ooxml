import { beforeAll, describe, expect, it, vi } from 'vitest';
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { loadWorkbook } from 'ooxml-core/xlsx/load';
import type { Workbook } from 'ooxml-core/xlsx';
import type { DataSourceCustomization } from 'ooxml-core/embedding';
import { connectionsOf } from 'ooxml-core/xlsx/links';
import { connectionsPaneCommand } from './commands/connections';
import { createTestContext } from './commands/test-support';
import { createConnectionsPaneSlot } from './connections-pane-slot';

const FIXTURE = path.join(
	import.meta.dirname,
	'../../../core/xlsx/__fixtures__/excel-connection-text-query.xlsx',
);
let bytes: Uint8Array;
beforeAll(() => {
	bytes = new Uint8Array(readFileSync(FIXTURE));
});

async function open(change?: (workbook: Workbook) => void) {
	const workbook = await loadWorkbook(bytes, { fileName: 'people.xlsx' });
	change?.(workbook);
	const ctx = createTestContext(workbook);
	ctx.commands.registerAll([connectionsPaneCommand()]);
	const pane = createConnectionsPaneSlot(ctx);
	const opener = document.createElement('button');
	ctx.root.append(opener, pane.element);
	opener.focus();
	await ctx.commands.run('data.queries-connections');
	const names = () =>
		[...pane.element.querySelectorAll('[role="tabpanel"]:not([hidden]) [role="option"]')].map(
			(option) => option.textContent,
		);
	const button = (label: string) =>
		[...pane.element.querySelectorAll('button')].find((b) => b.textContent === label)!;
	return { ctx, pane, opener, names, button };
}

describe('Queries & Connections pane', () => {
	it('opens beside the sheet, follows edits and closes with Escape', async () => {
		const { ctx, pane, opener, names, button } = await open();
		expect(pane.element.hidden).toBe(false);
		// Its buttons and lists use the dialogs' styles, which no dialog has loaded yet.
		expect(button('Refresh').className).toBe('xve-btn');
		expect(ctx.root.querySelector('style')?.textContent).toContain('.xve-btn {');
		expect(ctx.commands.get('data.queries-connections')?.checked?.(ctx)).toBe(true);
		expect(names()).toEqual(['people']);
		expect(pane.element.querySelector('[role="status"]')?.textContent).toContain('Loaded to');
		expect(button('Refresh').disabled).toBe(true);
		expect(button('Refresh').title).toContain('provide its data');

		const { setConnectionProperties } = await import('ooxml-core/xlsx/links');
		const session = ctx.session()!;
		setConnectionProperties(session, connectionsOf(session.workbook)[0]!.id, { name: 'Staff' });
		pane.refresh();
		expect(names()).toEqual(['Staff']);
		session.undo();
		pane.refresh();
		expect(names()).toEqual(['people']);

		ctx.setReadOnly(true);
		pane.refresh();
		expect(button('Properties...').disabled).toBe(true);
		expect(button('Delete').disabled).toBe(true);

		pane.element.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }),
		);
		expect(pane.element.hidden).toBe(true);
		expect(ctx.root.activeElement).toBe(opener);
	});

	it('refreshes through the host and keeps the outcome with the connection', async () => {
		const { ctx, pane, button } = await open();
		const sources: DataSourceCustomization = {
			connections: { refresh: async () => ({ columns: ['Name', 'Age'], rows: [['Cy', 5]] }) },
		};
		ctx.dataSources = () => sources;
		pane.refresh();
		expect(button('Refresh').disabled).toBe(false);
		button('Refresh').click();
		expect(button('Refresh').disabled).toBe(true);
		await vi.waitFor(() =>
			expect(pane.element.querySelector('[role="status"]')?.textContent).toContain(
				'1 row(s) loaded.',
			),
		);
		expect(button('Refresh').disabled).toBe(false);
	});

	it('lists Power Query queries on their own page', async () => {
		const { pane, names } = await open((workbook) => {
			const [connection] = connectionsOf(workbook);
			workbook.dataConnections = {
				connections: [{ ...connection!, powerQuery: true, queryName: 'people' }],
				removedIds: [],
			};
		});
		expect(names()).toEqual(['people']);
		const [queries, connections] = pane.element.querySelectorAll<HTMLElement>('[role="tab"]');
		expect(queries!.getAttribute('aria-selected')).toBe('true');
		connections!.click();
		expect(names()).toEqual([]);
		expect(pane.element.querySelector('[role="status"]')?.textContent).toBe(
			'This workbook has no data connections.',
		);
	});
});
