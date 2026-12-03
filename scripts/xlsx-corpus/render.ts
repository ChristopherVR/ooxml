import { createHash } from 'node:crypto';
import { readFile, writeFile } from 'node:fs/promises';
import { basename, join } from 'node:path';
import { compareWorkbooks, formatAddress, loadXlsx, saveXlsx } from '../../src/core/xlsx';
import { exportXlsxPdf } from '../../src/core/xlsx/pdf-export';
import { readFonts } from '../corpus/fonts';

const [input, output, expectedDigest, fontManifest, printProfile = 'excel', displayDpi] =
	process.argv.slice(2);
if (
	!input ||
	!output ||
	!expectedDigest ||
	!/^[a-f0-9]{64}$/.test(expectedDigest) ||
	(printProfile !== 'excel' && printProfile !== 'calc')
) {
	throw new Error(
		'Usage: bun render.ts INPUT.xlsx OUTPUT_DIR SHA256 [FONTS.json] [excel|calc] [CALC_DISPLAY_DPI]',
	);
}

function digest(bytes: Uint8Array) {
	return createHash('sha256').update(bytes).digest('hex');
}

const source = await readFile(input);
if (digest(source) !== expectedDigest) throw new Error('XLSX differs from its pinned digest.');

const errors: Record<string, string> = {};
async function measure<T>(step: string, operation: () => Promise<T>) {
	try {
		return await operation();
	} catch (error) {
		errors[step] = error instanceof Error ? error.message : String(error);
		return undefined;
	}
}

const workbook = await measure('load', () => loadXlsx(source));
if (!workbook) {
	console.log(JSON.stringify({ errors }));
	process.exit(0);
}

const roundtrip = await measure('roundtrip', async () => {
	const saved = await saveXlsx(workbook);
	const reopened = await loadXlsx(saved);
	const comparison = compareWorkbooks(workbook, reopened, { maxDifferences: 1000 });
	const byKind: Record<string, number> = {};
	const examples: { kind: string; sheet?: string; address?: string }[] = [];
	function count(kind: string, sheet?: string, address?: string) {
		byKind[kind] = (byKind[kind] ?? 0) + 1;
		if (examples.length < 15)
			examples.push({ kind, ...(sheet && { sheet }), ...(address && { address }) });
	}
	for (const difference of comparison.workbook) count(difference.kind);
	for (const sheet of comparison.sheets) {
		for (const difference of sheet.structure) count(difference.kind, sheet.name);
		for (const cell of sheet.cells) count(cell.kind, sheet.name, formatAddress(cell.address));
	}
	await writeFile(join(output, basename(input)), saved);
	return {
		sha256: digest(saved),
		count: comparison.count,
		truncated: comparison.truncated,
		byKind,
		examples,
		categories: comparison.categories,
		notCompared: comparison.notCompared,
		warnings: reopened.warnings,
	};
});

const pdf = await measure('pdf', async () => {
	const result = await exportXlsxPdf(workbook, {
		printProfile,
		...(displayDpi && { calcDisplayDpi: Number(displayDpi) }),
		fonts: fontManifest ? await readFonts(fontManifest) : [],
		fileName: basename(input),
		locale: 'en-US',
		now: new Date('2026-01-01T00:00:00Z'),
	}).catch((error: unknown) => {
		if (
			error instanceof RangeError &&
			error.message === 'The selected worksheets have no printable pages.'
		) {
			return undefined;
		}
		throw error;
	});
	if (!result) return { pages: 0 };
	const { bytes, report } = result;
	await writeFile(join(output, 'output.pdf'), bytes);
	return report;
});

console.log(
	JSON.stringify({
		sheets: workbook.sheets.map(({ name, state }) => ({ name, state })),
		warnings: workbook.warnings,
		roundtrip,
		pdf,
		errors,
	}),
);
