import { expect, it, vi } from 'vitest';
import type { GetDataProvider } from 'ooxml-core/embedding';
import { connectionCommands } from 'ooxml-core/xlsx/ui';
import { createTestContext } from '../commands/test-support';
import { openGetData } from './get-data';

it('offers only the Get Data sources the host serves', () => {
	const ctx = createTestContext();
	ctx.commands.registerAll(connectionCommands());
	const web = ctx.commands.get('data.get-data-web')!;
	expect(web.enabled?.(ctx)).toBe(false);
	expect(typeof web.unavailable === 'function' && web.unavailable(ctx)).toContain('Power Query');
	ctx.dataSources = () => ({ getData: { kinds: ['web'], load: async () => undefined } });
	expect(web.enabled?.(ctx)).toBe(true);
	expect(ctx.commands.get('data.get-data-database')!.enabled?.(ctx)).toBe(false);
	ctx.setReadOnly(true);
	expect(ctx.commands.isEnabled('data.get-data-web')).toBe(false);
});

it('loads a host table onto a new sheet and does nothing when the user cancels', async () => {
	const ctx = createTestContext();
	const load = vi.fn<GetDataProvider['load']>(async () => undefined);
	ctx.dataSources = () => ({ getData: { kinds: ['web'], load } });
	await openGetData(ctx, { kind: 'web' });
	expect(ctx.workbook()!.sheets).toHaveLength(1);
	load.mockResolvedValue({ name: 'Rates', columns: ['Code', 'Rate'], rows: [['EUR', 1.1]] });
	await openGetData(ctx, { kind: 'web' });
	expect(load.mock.lastCall?.[0]).toMatchObject({ kind: 'web', maxRows: expect.any(Number) });
	const added = ctx.workbook()!.sheets[1]!;
	expect(added.name).toBe('Rates');
	expect(added.tables[0]?.columns.map((c) => c.name)).toEqual(['Code', 'Rate']);
	expect(ctx.activeSheet()).toBe(1);
	// A source the host does not serve is never asked for.
	await openGetData(ctx, { kind: 'database' });
	expect(load).toHaveBeenCalledTimes(2);
});
