/**
 * Font names of a loaded deck in the `[ngStyle]` maps Angular binds: the connector label's and the
 * table cell's. Pure helpers, no TestBed.
 */
import JSZip from 'jszip';
import { PptxHandler } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import { loadStyleTextDeck, UNUSUAL_FONT } from '../../../shared/test-utils/style-text-deck.mjs';
import { buildOverlayBlockStyle, buildSegmentStyle } from './connector-text-overlay.component';
import { buildTableViewModel } from './table-renderer-helpers';

describe('font names of a loaded deck in Angular styles', () => {
	it('writes the label and the table style font as one quoted family', async () => {
		const { connector, table, tableStyleMap } = await loadStyleTextDeck(PptxHandler, JSZip);
		const family = `"${UNUSUAL_FONT}", `;

		const [segment] = connector.textSegments!;
		expect(segment.style.fontFamily).toBe(UNUSUAL_FONT);
		const run = buildSegmentStyle(segment, connector.textStyle);
		expect(run.fontFamily?.startsWith(family)).toBe(true);
		expect(run.fontWeight).toBe('normal');
		const block = buildOverlayBlockStyle({ fontFamily: UNUSUAL_FONT });
		expect(block.fontFamily?.startsWith(family)).toBe(true);

		const [row] = buildTableViewModel(table, { tableStyleMap });
		const cell = row.cells[0].tdStyle;
		expect(cell['font-family']?.toString().startsWith(family)).toBe(true);
		expect(cell['color']).toBe('#224466');
	});
});
