// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { renderTable } from './print-table';

it('draws text aligned across a vertical merge below its first row, unclipped', () => {
	const paragraph = { kind: 'paragraph' as const, blockId: 'm', yPx: 0, heightPx: 20, lines: [] };
	const geometry = (extra = {}) => ({
		xPx: 0,
		widthPx: 100,
		paddingLeftPx: 0,
		paddingRightPx: 0,
		contentHeightPx: 20,
		...extra,
	});
	const table = renderTable(
		{
			kind: 'table',
			blockId: 't',
			yPx: 0,
			heightPx: 100,
			rows: [
				{
					yPx: 0,
					heightPx: 30,
					repeated: false,
					cells: [[paragraph]],
					geometry: [
						geometry({ verticalAlign: 'center' as const, mergeRows: 3, alignmentHeightPx: 100 }),
					],
				},
				{ yPx: 30, heightPx: 70, repeated: false, cells: [[]], geometry: [geometry()] },
			],
		},
		100,
		() => document.createElement('span'),
	);
	const [first, second] = Array.from(table.querySelectorAll<HTMLElement>('.dve-print-row'));
	const cell = first!.querySelector<HTMLElement>('.dve-print-cell')!;
	expect(cell.style.overflow).toBe('visible');
	expect(first!.style.zIndex).toBe('1');
	expect(cell.querySelector<HTMLElement>('.dve-print-cell-content')!.style.top).toBe('40px');
	expect(second!.querySelector<HTMLElement>('.dve-print-cell')!.style.overflow).toBe('');
});

it('turns merged content at the bottom of the visible merge', () => {
	const paragraph = {
		kind: 'paragraph' as const,
		blockId: 'vertical',
		yPx: 0,
		heightPx: 20,
		lines: [],
	};
	const table = renderTable(
		{
			kind: 'table',
			blockId: 't',
			yPx: 0,
			heightPx: 100,
			rows: [
				{
					yPx: 0,
					heightPx: 30,
					repeated: false,
					cells: [[paragraph]],
					geometry: [
						{
							xPx: 0,
							widthPx: 25,
							paddingLeftPx: 0,
							paddingRightPx: 0,
							contentHeightPx: 0,
							mergeRows: 2,
							textRotation: { degrees: 270, xPx: 3, yPx: 97, lengthPx: 94, cellHeightPx: 100 },
						},
					],
				},
				{ yPx: 30, heightPx: 70, repeated: false, cells: [[]] },
			],
		},
		25,
		() => document.createElement('span'),
	);
	const content = table.querySelector<HTMLElement>('.dve-print-cell-content');
	expect(content?.style.transform).toBe('rotate(270deg)');
	expect(content?.style.top).toBe('97px');
	expect(content?.style.width).toBe('94px');
});

it('turns and clips merged text to the frame measured for the current page', () => {
	const table = renderTable(
		{
			kind: 'table',
			blockId: 't',
			yPx: 0,
			heightPx: 100,
			rows: [
				{
					yPx: 0,
					heightPx: 30,
					repeated: false,
					cells: [[{ kind: 'paragraph', blockId: 'm', yPx: 0, heightPx: 20, lines: [] }]],
					geometry: [
						{
							xPx: 0,
							widthPx: 30,
							paddingLeftPx: 2,
							paddingRightPx: 2,
							contentHeightPx: 0,
							mergeRows: 2,
							textFrame: { xPx: 2, yPx: 3, widthPx: 26, heightPx: 90, rotation: 270 },
						},
					],
				},
			],
		},
		100,
		() => document.createElement('span'),
	);
	const frame = table.querySelector<HTMLElement>('.dve-print-cell-content');
	expect(frame?.style.width).toBe('90px');
	expect(frame?.style.height).toBe('26px');
	expect(frame?.style.transform).toBe('matrix(0, -1, 1, 0, 2, 93)');
	expect(frame?.style.overflow).toBe('hidden');
	expect(frame?.querySelector('span')).toBeTruthy();
});
