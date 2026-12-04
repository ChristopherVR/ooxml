import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { connectionsOf } from './connections-read';
import { deleteConnection, setConnectionProperties } from './session-api';

// Written by Excel: a text query table over people.csv (refresh on open, every 15 minutes,
// background off, description "My description"), and two OLE DB connections (no query tables).
const fixture = (name: string) =>
	readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', name));
const text = (zip: JSZip, name: string) => zip.file(name)?.async('string');

describe('Queries & Connections', () => {
	it('lists connections with their properties and the query tables that use them', async () => {
		const wb = await loadXlsx(fixture('excel-connection-text-query.xlsx'));
		expect(connectionsOf(wb)).toEqual([
			expect.objectContaining({
				id: 1,
				name: 'people',
				description: 'My description',
				kind: 'text',
				refreshOnLoad: true,
				interval: 15,
				background: false,
				queryTables: ['people'],
			}),
		]);
		const oledb = await loadXlsx(fixture('excel-connections-oledb.xlsx'));
		expect(connectionsOf(oledb).map((c) => [c.name, c.kind, c.background, c.queryTables])).toEqual([
			['Conn A', 'oledb', true, []],
			['Conn B', 'oledb', true, []],
		]);
	});

	it('edits properties, saves them as Excel writes them and undoes', async () => {
		const wb = await loadXlsx(fixture('excel-connection-text-query.xlsx'));
		const s = createEditSession(wb);
		expect(
			setConnectionProperties(s, 1, {
				name: 'People list',
				description: '',
				refreshOnLoad: false,
				interval: null,
				background: true,
			}),
		).toBe(true);
		const zip = await JSZip.loadAsync(await saveXlsx(wb));
		const connection = (await text(zip, 'xl/connections.xml')) ?? '';
		expect(connection).toContain('name="People list"');
		expect(connection).toContain('background="1"');
		expect(connection).not.toMatch(/refreshOnLoad|interval|description/);
		expect(connection).toContain('<textPr prompt="0"');
		const query = (await text(zip, 'xl/queryTables/queryTable1.xml')) ?? '';
		expect(query).not.toMatch(/refreshOnLoad|backgroundRefresh/);
		const again = await loadXlsx(await saveXlsx(wb));
		expect(connectionsOf(again)[0]).toMatchObject({ name: 'People list', background: true });
		s.undo();
		expect(connectionsOf(wb)[0]).toMatchObject({ name: 'people', interval: 15 });
	});

	it('rejects a taken or blank name and a bad interval', async () => {
		const s = createEditSession(await loadXlsx(fixture('excel-connections-oledb.xlsx')));
		expect(() => setConnectionProperties(s, 1, { name: 'conn b' })).toThrow('already exists');
		expect(() => setConnectionProperties(s, 1, { name: ' ' })).toThrow();
		expect(() => setConnectionProperties(s, 1, { interval: 0.5 })).toThrow();
		expect(() => setConnectionProperties(s, 9, { name: 'x' })).toThrow('does not exist');
	});

	it('removes an unused connection and marks a used one deleted, as Excel does', async () => {
		const wb = await loadXlsx(fixture('excel-connections-oledb.xlsx'));
		const s = createEditSession(wb);
		expect(deleteConnection(s, 1)).toBe('removed');
		let xml = (await text(await JSZip.loadAsync(await saveXlsx(wb)), 'xl/connections.xml')) ?? '';
		expect(xml).not.toContain('Conn A');
		expect(xml).toContain('Conn B');
		expect(deleteConnection(s, 2)).toBe('removed');
		const zip = await JSZip.loadAsync(await saveXlsx(wb));
		expect(zip.file('xl/connections.xml')).toBeNull();
		expect(await text(zip, 'xl/_rels/workbook.xml.rels')).not.toContain('connections');
		s.undo();
		s.undo();
		xml = (await text(await JSZip.loadAsync(await saveXlsx(wb)), 'xl/connections.xml')) ?? '';
		expect(xml).toContain('Conn A');

		const used = await loadXlsx(fixture('excel-connection-text-query.xlsx'));
		const us = createEditSession(used);
		expect(deleteConnection(us, 1)).toBe('marked');
		expect(connectionsOf(used)).toEqual([]);
		const saved = await text(await JSZip.loadAsync(await saveXlsx(used)), 'xl/connections.xml');
		expect(saved).toContain('deleted="1"');
	});
});
