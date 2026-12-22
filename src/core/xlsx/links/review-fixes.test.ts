import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import { createCalcEngine } from '../formula/engine';
import { isSpilledCell } from '../formula/spill';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { externalLinksOf } from './external-eval';
import { headerNames } from '../edit/connection-refresh';
import { dataEditBlock, displayAddress } from '../ui/commands/data-edit-block';
import { ConnectionError, LinkError } from './index';
import { queryTargets } from './query-targets';
import {
	applyConnectionData,
	breakLink,
	changeLinkSource,
	deleteConnection,
	setConnectionProperties,
} from './session-api';

const fixture = (name: string) =>
	readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', name));

/** A fixture with `edit` applied to its package. */
async function patched(name: string, edit: (zip: JSZip) => Promise<void> | void) {
	const zip = await JSZip.loadAsync(fixture(name));
	await edit(zip);
	return loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
}

describe('link caches are model data', () => {
	it('keeps the cached values through a structured clone and a recalculation', async () => {
		const wb = structuredClone(await loadXlsx(fixture('excel-external-links.xlsx')));
		createCalcEngine(wb).recalculateAll();
		expect(getCell(wb.sheets[0]!, 0, 0)?.value).toBe(5);
		expect(externalLinksOf(wb)).toHaveLength(2);
		const saved = await loadXlsx(await saveXlsx(wb));
		expect(getCell(saved.sheets[0]!, 0, 0)?.value).toBe(5);
	});

	it('keeps an unreadable link in its place so [n] still counts by position', async () => {
		const wb = await patched('excel-external-links.xlsx', async (zip) => {
			const rels = 'xl/_rels/workbook.xml.rels';
			const xml = (await zip.file(rels)?.async('string')) ?? '';
			// The first link's relationship goes: its externalReference has no part to read.
			zip.file(
				rels,
				xml.replace(/<Relationship\b[^>]*externalLinks\/externalLink1\.xml"[^>]*\/>/, ''),
			);
		});
		const links = externalLinksOf(wb);
		expect(links).toHaveLength(2);
		expect(links[0]?.part).toBe('');
		expect(links[1]?.target).toBe('srcC.xlsx');
	});
});

describe('Change Source on a missing link', () => {
	it('turns an xlPathMissing relationship into a path', async () => {
		const wb = await patched('excel-external-links.xlsx', async (zip) => {
			const rels = 'xl/externalLinks/_rels/externalLink1.xml.rels';
			const xml = (await zip.file(rels)?.async('string')) ?? '';
			zip.file(
				rels,
				xml.replace(/relationships\/externalLinkPath/g, 'relationships/xlPathMissing'),
			);
		});
		changeLinkSource(createEditSession(wb), 0, 'C:\\Data\\srcB.xlsx');
		const out = await JSZip.loadAsync(await saveXlsx(wb));
		const rels =
			(await out.file('xl/externalLinks/_rels/externalLink1.xml.rels')?.async('string')) ?? '';
		expect(rels).toContain('relationships/externalLinkPath');
		expect(rels).not.toContain('xlPathMissing');
	});
});

describe('Break Link and parts it does not rewrite', () => {
	it('refuses while a chart reads the link or a later one', async () => {
		const wb = await patched('excel-external-links.xlsx', (zip) => {
			zip.file('xl/charts/chart1.xml', '<c:chartSpace><c:f>[2]Data!$A$1</c:f></c:chartSpace>');
		});
		const session = createEditSession(wb);
		expect(() => breakLink(session, 0)).toThrow(LinkError);
		expect(externalLinksOf(wb)).toHaveLength(2);
	});

	it('turns chart data that reads the link into literal values', async () => {
		const plain = await loadXlsx(fixture('excel-external-links.xlsx'));
		const edit = createEditSession(plain);
		edit.setRangeValues(0, { row: 0, col: 5 }, [[5], [7]]);
		edit.addChart(0, {
			anchor: { from: { row: 6, col: 1, rowOffset: 0, colOffset: 0 } },
			chartType: 'column',
			showLegend: true,
			series: [{ valuesRef: `${plain.sheets[0]!.name}!$F$1:$F$2`, categories: [], values: [5, 7] }],
		});
		const zip = await JSZip.loadAsync(await saveXlsx(plain));
		const part = Object.keys(zip.files).find((name) => /^xl\/charts\/chart\d+\.xml$/.test(name))!;
		const xml = await zip.file(part)!.async('string');
		const linked = xml.replace(/>[^<>]*\$F\$1:\$F\$2</g, '>[1]Data!$A$1:$A$2<');
		expect(linked).not.toBe(xml);
		zip.file(part, linked);
		const wb = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		const session = createEditSession(wb);
		breakLink(session, 0);
		const out = await JSZip.loadAsync(await saveXlsx(wb));
		const charts = Object.keys(out.files).filter((name) =>
			/^xl\/charts\/chart\d+\.xml$/.test(name),
		);
		const saved = await out.file(charts[0]!)!.async('string');
		expect(saved).toContain('numLit');
		expect(saved).not.toContain('[1]');
		expect(saved).toMatch(/<(?:c:)?v>5<[\s\S]*<(?:c:)?v>7</);
		session.undo();
		const chart = wb.sheets[0]!.drawings.find((drawing) => drawing.kind === 'chart')!;
		expect(JSON.stringify(chart)).toContain('[1]Data!$A$1:$A$2');
	});

	it('keeps the values a spilled link formula wrote', async () => {
		const wb = await loadXlsx(fixture('excel-external-links.xlsx'));
		const session = createEditSession(wb);
		session.setCellInput(0, 6, 0, '=[1]Data!$A$1:$A$2');
		createCalcEngine(wb).recalculateAll();
		const sheet = wb.sheets[0]!;
		const below = getCell(sheet, 7, 0);
		expect(isSpilledCell(below)).toBe(true);
		breakLink(session, 0);
		createCalcEngine(wb).recalculateAll();
		expect(getCell(sheet, 6, 0)?.formula).toBeUndefined();
		expect(getCell(sheet, 7, 0)?.value).toBe(below?.value);
		expect(isSpilledCell(getCell(sheet, 7, 0))).toBe(false);
	});
});

describe('connections in use elsewhere', () => {
	it('refuses to delete a connection a PivotTable cache reads', async () => {
		const wb = await patched('excel-connections-oledb.xlsx', (zip) => {
			zip.file(
				'xl/pivotCache/pivotCacheDefinition1.xml',
				'<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="external" connectionId="1"/></pivotCacheDefinition>',
			);
		});
		expect(() => deleteConnection(createEditSession(wb), 1)).toThrow(ConnectionError);
	});
});

describe('refresh details', () => {
	const load = () => loadXlsx(fixture('excel-connection-text-query.xlsx'));

	it('names headers as Excel does', () => {
		expect(headerNames(['Name', '', 'name', 'Name'])).toEqual([
			'Name',
			'Column2',
			'name2',
			'Name3',
		]);
	});

	it('keeps the header row when the provider sends no column names', async () => {
		const wb = await load();
		const before = [0, 1].map((c) => getCell(wb.sheets[0]!, 0, c)?.value);
		applyConnectionData(createEditSession(wb), 1, { rows: [['Ann', 31]] });
		expect([0, 1].map((c) => getCell(wb.sheets[0]!, 0, c)?.value)).toEqual(before);
		expect(getCell(wb.sheets[0]!, 1, 0)?.value).toBe('Ann');
	});

	it('refuses a different number of columns and changes nothing', async () => {
		const wb = await load();
		const session = createEditSession(wb);
		expect(() =>
			applyConnectionData(session, 1, { columns: ['A', 'B', 'C'], rows: [['x', 1, 2]] }),
		).toThrow(/different number of columns/);
		expect(getCell(wb.sheets[0]!, 1, 0)?.value).not.toBe('x');
		expect(session.canUndo()).toBe(false);
	});

	it('does not guess an ExternalData_n name for a query table', async () => {
		const wb = await load();
		const name = wb.definedNames.find((n) => n.name === 'people');
		if (name) name.name = 'ExternalData_1';
		expect(queryTargets(wb, 1)).toEqual([]);
	});
});

describe('connection properties still validate', () => {
	it('rejects an empty name', async () => {
		const wb = await loadXlsx(fixture('excel-connection-text-query.xlsx'));
		expect(() => setConnectionProperties(createEditSession(wb), 1, { name: ' ' })).toThrow(
			ConnectionError,
		);
	});
});

describe('when links and connections may change', () => {
	const ctx = (over: Record<string, unknown>) =>
		({ readOnly: () => false, ...over }) as unknown as Parameters<typeof dataEditBlock>[0];

	it('is allowed in an ordinary workbook', () => {
		expect(dataEditBlock(ctx({}))).toBeUndefined();
	});
	it('is refused when read only or shared', () => {
		expect(dataEditBlock(ctx({ readOnly: () => true }))).toMatch(/read only/);
		expect(dataEditBlock(ctx({ isCollaborating: () => true }))).toMatch(/shared/);
		expect(dataEditBlock(ctx({ collaborationActive: () => true }))).toMatch(/shared/);
	});
	it('hides credentials of a shown address', () => {
		expect(displayAddress('https://user:secret@host.example/data.xlsx')).toBe(
			'https://host.example/data.xlsx',
		);
		expect(displayAddress('C:\\Data\\a.xlsx')).toBe('C:\\Data\\a.xlsx');
	});
});
