import { loadDocx } from '../../../docx/parse';
import { docx, p } from '../../../docx/test-support/compare-docs';
import { withStreamedAppProperties } from '../../../opc/__fixtures__/oversized-app';
import { PROPERTY_PART_NAMES } from '../../../opc/properties/index';
import { DeferredPartMap } from '../../../xlsx/read/deferred-parts';
import { loadXlsx } from '../../../xlsx/read/load';
import { createWorkbook } from '../../../xlsx/workbook';
import { saveXlsx } from '../../../xlsx/write';
import type { SecurityCase } from '../case';

// A few kilobytes of package holding megabytes of `docProps/app.xml` (issue 701: 92 KB carrying
// 48 MB): every open inflated, decoded, parsed and cloned the part although nothing laid out
// comes from it, so a small file cost seconds and hundreds of megabytes.
const APP_BYTES = 128 * 1024 * 1024;

export const cases: readonly SecurityCase[] = [
	{
		// Unfixed: about 280 MB of heap and a second; fixed: about 25 MB.
		name: 'an oversized extended-properties part is not inflated or parsed when a document opens',
		limits: { ms: 3_000, heapMb: 96 },
		async run() {
			const bytes = await withStreamedAppProperties(await docx(p('x')), APP_BYTES);
			const { model } = await loadDocx(bytes);
			return { template: model.packageProperties?.app.template?.length ?? 0 };
		},
		expected: { template: 0 },
	},
	{
		// The part's bytes live outside the JS heap, so the observation is that it stays compressed.
		name: 'an oversized extended-properties part is not inflated or parsed when a workbook opens',
		limits: { ms: 3_000, heapMb: 96 },
		async run() {
			const pkg = await saveXlsx(createWorkbook());
			const workbook = await loadXlsx(await withStreamedAppProperties(pkg, APP_BYTES));
			const parts = workbook.source?.parts;
			return {
				template: workbook.properties.template?.length ?? 0,
				compressed:
					parts instanceof DeferredPartMap &&
					parts.deferredSize(PROPERTY_PART_NAMES.app) !== undefined,
			};
		},
		expected: { template: 0, compressed: true },
	},
];
