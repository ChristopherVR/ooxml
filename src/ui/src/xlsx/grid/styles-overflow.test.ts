// Text that overflows into empty neighbours paints a sheet-coloured box so the interior gridlines it
// crosses stay hidden, as in Excel. The box covered its own last pixel row and column too, where the
// row's bottom gridline and the overflow's right-edge gridline sit (the gridline layer draws them at
// rowTop(row + 1) - 1 and colLeft(col + 1) - 1), so those lines broke under every overflowing entry.
// jsdom does no layout, so this pins the rule; the picture itself is a browser check.
import { describe, expect, it } from 'vitest';
import { GRID_CSS } from './styles';

const rules = GRID_CSS.split('\n');
const rule = (prefix: string) => rules.find((line) => line.startsWith(prefix));

describe('the overflow box keeps the edge gridlines', () => {
	it('fills one pixel short of its right and bottom edges, in the sheet colour', () => {
		const over = rule('.xg-t.xg-over{');
		expect(over).toBeDefined();
		// Not a full-box colour: a one-colour image sized to all but the last pixel row and column.
		expect(over).not.toMatch(/^\.xg-t\.xg-over\{background:var\(/);
		expect(over).toContain('calc(100% - 1px) calc(100% - 1px) no-repeat');
		expect(over?.match(/var\(--xve-sheet-bg, var\(--office-paper, #fff\)\)/g)).toHaveLength(2);
	});

	it('stays transparent over a sheet background and over a filled cell, after the fill rule', () => {
		const at = (prefix: string) => rules.findIndex((line) => line.startsWith(prefix));
		const over = at('.xg-t.xg-over{');
		expect(
			rule('.xg-view[data-sheet-background] .xg-t.xg-over{background:transparent}'),
		).toBeDefined();
		expect(rules[at('.xg-c[style*="background-color"]>.xg-t.xg-over')]).toContain(
			'.xg-c-fill>.xg-t.xg-over{background:transparent}',
		);
		expect(at('.xg-view[data-sheet-background] .xg-t.xg-over')).toBeGreaterThan(over);
		expect(at('.xg-c[style*="background-color"]>.xg-t.xg-over')).toBeGreaterThan(over);
	});
});
