import JSZip from 'jszip';
import {
	connectorLabelBlockStyle,
	connectorLabelSegmentStyle,
	cssDeclarationValue,
} from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import { loadStyleTextDeck, UNUSUAL_FONT } from '../../../../shared/test-utils/style-text-deck.mjs';
import { buildTableRows } from '../render/table-view';
import { styleToString } from './css';

describe('font names of a loaded deck in style attributes', () => {
	it('writes the label and the table style font as one quoted family', async () => {
		const { connector, table, tableStyleMap } = await loadStyleTextDeck(PptxHandler, JSZip);
		const family = `font-family: "${UNUSUAL_FONT}", `;

		const [segment] = connector.textSegments!;
		expect(segment.style.fontFamily).toBe(UNUSUAL_FONT);
		const run = styleToString(connectorLabelSegmentStyle(segment, connector.textStyle));
		expect(run).toContain(family);
		expect(run).toContain('; color: #');

		const [row] = buildTableRows(table.tableData!, { tableStyleMap });
		expect(row.cells[0].style).toContain(family);
		expect(row.cells[0].style).toContain('color: #224466');

		for (const text of [run, row.cells[0].style]) {
			for (const value of text.split(/; (?=[a-z-]+: )/u)) {
				expect(cssDeclarationValue(value.slice(value.indexOf(':') + 1)), value).toBeDefined();
			}
		}
		expect(styleToString(connectorLabelBlockStyle({ fontFamily: UNUSUAL_FONT }))).toContain(family);
	});
});
