// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { renderTable } from './print-table';

const edge = { widthPx: 1, style: 'solid' as const, color: '#123456' };
const frameEdge = { widthPx: 2, style: 'solid' as const, color: '#FF0000' };
const cell = (xPx: number) => ({
	xPx,
	widthPx: 80,
	paddingLeftPx: 5,
	paddingRightPx: 5,
	contentHeightPx: 16,
	shadingFill: '#EEEEEE',
	borders: { left: edge, top: edge, right: edge, bottom: edge },
	box: { topPx: 16, heightPx: 18 },
});

it('draws each cell of a table with cell spacing in its own box inside the frame', () => {
	const table = renderTable(
		{
			kind: 'table',
			blockId: 'table',
			yPx: 0,
			heightPx: 50,
			rows: [
				{
					yPx: 0,
					heightPx: 50,
					repeated: false,
					cells: [[], []],
					geometry: [cell(16), cell(112)],
					frame: {
						xPx: 0,
						widthPx: 208,
						shading: '#FFFF99',
						borders: { top: frameEdge, left: frameEdge, right: frameEdge, bottom: frameEdge },
					},
				},
			],
		},
		208,
		() => document.createElement('div'),
	);
	const cells = [...table.querySelectorAll<HTMLElement>('.dve-print-cell')];
	expect(cells.map(({ style }) => [style.left, style.width, style.top, style.height])).toEqual([
		['16px', '80px', '16px', '18px'],
		['112px', '80px', '16px', '18px'],
	]);
	for (const { style } of cells)
		for (const side of ['borderTop', 'borderRight', 'borderBottom', 'borderLeft'] as const)
			expect(style[side]).toContain('1px solid');
	const row = cells[0]!.parentElement!;
	const frame = row.firstElementChild as HTMLElement;
	expect(frame.classList.contains('dve-print-cell')).toBe(false);
	expect(frame.style.borderTop).toContain('2px solid');
	expect(frame.style.backgroundColor).toBe('rgb(255, 255, 153)');
});
