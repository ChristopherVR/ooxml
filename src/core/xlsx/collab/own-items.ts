// A room of an older build says nothing about the lists and settings that came later, so each peer
// keeps its own (`STAMPS`). Once a peer of a newer build brings some into the room, that silence
// would read as "everybody deleted them". So what another peer has of its own at that moment is held
// here: reading leaves it, and the peer publishes it at once, or as soon as it may write.
import type { DrawingObject, Workbook, Worksheet } from '../model';
import type { Stamp } from './schema';

const DRAWN: Partial<Record<DrawingObject['kind'], Stamp>> = {
	chart: 'parts',
	ink: 'ink',
	image: 'settings',
	slicer: 'slicers',
	timeline: 'slicers',
	// Other drawings that nobody can share are of this kind too: holding those does no harm.
	unsupported: 'shapes',
};

function* itemsOf(sheet: Worksheet, stamp: Stamp): Generator<unknown> {
	for (const drawing of sheet.drawings) if (DRAWN[drawing.kind] === stamp) yield drawing;
	if (stamp === 'pivots') yield* sheet.pivotTables ?? [];
	// Views are replaced whenever a table they filter changes, so their ids stand for them.
	if (stamp === 'views') for (const view of sheet.namedSheetViews ?? []) yield view.id;
	// Stands for the settings of the sheet that the room has not got.
	if (stamp === 'settings') yield sheet;
	if (stamp !== 'parts') return;
	for (const comment of sheet.comments) {
		yield comment;
		yield* comment.replies ?? [];
	}
	yield* sheet.conditionalFormats;
	yield* sheet.dataValidations;
	yield* sheet.hyperlinks;
	yield* sheet.tables;
}

/** Adds what `workbook` has of what `stamp` stands for. */
export function holdOwnItems(workbook: Workbook, stamp: Stamp, into: Set<unknown>): void {
	if (stamp === 'settings') into.add(workbook);
	for (const sheet of workbook.sheets) for (const item of itemsOf(sheet, stamp)) into.add(item);
}
