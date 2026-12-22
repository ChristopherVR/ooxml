/**
 * The catalogue of Table Design > Borders: PowerPoint's twelve entries, the edges each draws and
 * its menu icon.
 *
 * @module render/ribbon-galleries/table-border-entries
 */
import type { CellBorderEdge, CellSide } from 'ooxml-core/pptx';

export type Side = CellSide;
export type Diagonal = Exclude<CellBorderEdge, CellSide>;
export type EdgeClass =
	| 'outsideTop'
	| 'outsideBottom'
	| 'outsideLeft'
	| 'outsideRight'
	| 'insideH'
	| 'insideV';

export type TableBorderId =
	| 'noBorder'
	| 'allBorders'
	| 'outsideBorders'
	| 'insideBorders'
	| 'topBorder'
	| 'bottomBorder'
	| 'leftBorder'
	| 'rightBorder'
	| 'insideHorizontalBorder'
	| 'insideVerticalBorder'
	| 'diagonalDownBorder'
	| 'diagonalUpBorder';

export interface BorderEntry {
	id: TableBorderId;
	label: string;
	edges: readonly EdgeClass[];
	diagonal?: Diagonal;
	/** Tile path in a 20 x 20 box, drawn over a dotted 2 x 2 grid. */
	path: string;
}

const OUTSIDE: readonly EdgeClass[] = [
	'outsideTop',
	'outsideBottom',
	'outsideLeft',
	'outsideRight',
];
const INSIDE: readonly EdgeClass[] = ['insideH', 'insideV'];

export const BORDER_ENTRIES: readonly BorderEntry[] = [
	{ id: 'bottomBorder', label: 'Bottom Border', edges: ['outsideBottom'], path: 'M2 18h16' },
	{ id: 'topBorder', label: 'Top Border', edges: ['outsideTop'], path: 'M2 2h16' },
	{ id: 'leftBorder', label: 'Left Border', edges: ['outsideLeft'], path: 'M2 2v16' },
	{ id: 'rightBorder', label: 'Right Border', edges: ['outsideRight'], path: 'M18 2v16' },
	{ id: 'noBorder', label: 'No Border', edges: [...OUTSIDE, ...INSIDE], path: '' },
	{
		id: 'allBorders',
		label: 'All Borders',
		edges: [...OUTSIDE, ...INSIDE],
		path: 'M2 2h16v16H2zM2 10h16M10 2v16',
	},
	{ id: 'outsideBorders', label: 'Outside Borders', edges: OUTSIDE, path: 'M2 2h16v16H2z' },
	{ id: 'insideBorders', label: 'Inside Borders', edges: INSIDE, path: 'M2 10h16M10 2v16' },
	{
		id: 'insideHorizontalBorder',
		label: 'Inside Horizontal Border',
		edges: ['insideH'],
		path: 'M2 10h16',
	},
	{
		id: 'insideVerticalBorder',
		label: 'Inside Vertical Border',
		edges: ['insideV'],
		path: 'M10 2v16',
	},
	{
		id: 'diagonalDownBorder',
		label: 'Diagonal Down Border',
		edges: [],
		diagonal: 'diagonalDown',
		path: 'M2 2l16 16',
	},
	{
		id: 'diagonalUpBorder',
		label: 'Diagonal Up Border',
		edges: [],
		diagonal: 'diagonalUp',
		path: 'M2 18L18 2',
	},
];

/** A fixed tile from the catalogue path; never built from document text. */
export function borderTile(entry: BorderEntry): string {
	const grid =
		'<path d="M2 2h16v16H2zM2 10h16M10 2v16" fill="none" stroke="currentColor" stroke-opacity="0.35" stroke-dasharray="1 1.5"/>';
	// Read the path from the catalogue by id, so a caller's object never reaches the markup.
	const path = BORDER_ENTRIES.find((candidate) => candidate.id === entry.id)?.path;
	const line = path
		? `<path d="${path}" fill="none" stroke="currentColor" stroke-width="1.6"/>`
		: '';
	return `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 20 20" role="img" aria-hidden="true">${grid}${line}</svg>`;
}
