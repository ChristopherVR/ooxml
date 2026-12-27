// Loads what Excel saved from the acceptance workbooks (`xlsx-excel-acceptance.ps1 -Describe`) and
// prints where it differs from what we wrote: cells, hidden rows, tables, rules, views, slicers
// and PivotTables as this library reads them.
// Usage: bun scripts/xlsx-acceptance-reopen.ts <OutDir> [text in the names, several with |]
import { readFileSync, readdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { formatAddress, formatRange } from '../xlsx/address';
import { loadXlsxChartEngine } from '../xlsx/chart-engine';
import { readConnections } from '../xlsx/links/connections-read';
import type { Workbook } from '../xlsx/model';
import { loadXlsx } from '../xlsx/read/index';
import { slicerItems } from '../xlsx/slicer/items';
import { nameFilter } from './name-filter';

const [directory, only] = process.argv.slice(2);
if (!directory) throw new Error('Usage: bun scripts/xlsx-acceptance-reopen.ts <OutDir> [names]');

/** Keys that only name or place a thing in its file, which Excel numbers anew. */
const FILE_ONLY =
	/^(sourceXml|dxfId|styleId|uid|id|filterUid|filterId|queryTableFieldId|part|raw\w*|\w+Xml|\w+Part)$/;
const plain = (value: unknown): string =>
	JSON.stringify(value, (key, item) =>
		FILE_ONLY.test(key) ? undefined : item instanceof Map ? [...item] : item,
	);

function lines(wb: Workbook): string[] {
	const out: string[] = [];
	for (const { name, state } of wb.sheets) out.push(`sheet ${name} ${state ?? ''}`);
	for (const { name, formula, localSheet } of wb.definedNames)
		out.push(`name ${name}@${localSheet ?? 'workbook'} ${formula}`);
	for (const { name, type, deleted, queryTables } of readConnections(wb))
		out.push(`connection ${name} ${type} ${!!deleted} ${plain(queryTables)}`);
	for (const sheet of wb.sheets) {
		const at = (text: string) => out.push(`${sheet.name}: ${text}`);
		for (const [row, cells] of sheet.rows)
			for (const [col, cell] of cells)
				if (cell.value !== null || cell.formula !== undefined)
					at(`cell ${formatAddress({ row, col })} ${plain(cell.value)} ${cell.formula ?? ''}`);
		for (const [row, info] of sheet.rowInfo) if (info.hidden) at(`hidden row ${row + 1}`);
		if (sheet.autoFilter) at(`filter ${plain(sheet.autoFilter)}`);
		for (const table of sheet.tables)
			at(
				`table ${table.name} ${formatRange(table.range)} ${plain(table.columns.map(({ name, filter }) => [name, filter]))}`,
			);
		for (const { ranges, rules } of sheet.conditionalFormats)
			for (const rule of rules) at(`rule ${ranges.map(formatRange).join(' ')} ${plain(rule)}`);
		for (const view of sheet.namedSheetViews ?? []) at(`view ${plain(view)}`);
		for (const pivot of sheet.pivotTables ?? [])
			at(
				`pivot ${pivot.name} ${formatRange(pivot.location)} ${plain(pivot.calculatedFields ?? [])}`,
			);
	}
	for (const cache of wb.slicers?.caches ?? [])
		out.push(
			`slicer ${cache.name} ${plain(slicerItems(wb, cache).map(({ label, selected }) => [label, selected]))}`,
		);
	return out;
}

await loadXlsxChartEngine();
const saved = resolve(directory, 'saved');
let failed = false;
for (const file of readdirSync(saved).filter(nameFilter(only))) {
	try {
		const [ours, theirs] = [
			await loadXlsx(readFileSync(join(resolve(directory), file))),
			await loadXlsx(readFileSync(join(saved, file))),
		].map((wb) => new Set(lines(wb)));
		const lost = [...ours!].filter((line) => !theirs!.has(line));
		const added = [...theirs!].filter((line) => !ours!.has(line));
		console.log(`${file}: ${lost.length + added.length ? 'differs' : 'same'}`);
		for (const line of lost) console.log(`  - ${line}`);
		for (const line of added) console.log(`  + ${line}`);
	} catch (error) {
		failed = true;
		console.log(`${file}: NOT READABLE ${error instanceof Error ? error.message : String(error)}`);
	}
}
if (failed) process.exitCode = 1;
