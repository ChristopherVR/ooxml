// A room of an older build says nothing about the lists and settings that came later, so each peer
// keeps its own (`STAMPS`). Once a peer of a newer build brings some into the room, that silence
// would read as "everybody deleted them". So what another peer has of its own at that moment is held
// here: reading leaves it, and the peer publishes it at once, or as soon as it may write.
import type { Workbook, Worksheet } from '../model';
import { DRAWN_LISTS } from '../share/drawn';
import { isLateFormat } from './part-specs';
import { type Stamp, stampOf } from './schema';

function* itemsOf(sheet: Worksheet, stamp: Stamp): Generator<unknown> {
	// Drawings that nobody can share are of these kinds too: holding those does no harm.
	for (const drawing of sheet.drawings) {
		const list = DRAWN_LISTS[drawing.kind];
		if (list && stampOf(list) === stamp) yield drawing;
	}
	if (stamp === 'pivots') yield* sheet.pivotTables ?? [];
	// Views are replaced whenever a table they filter changes, so their ids stand for them.
	if (stamp === 'views') for (const view of sheet.namedSheetViews ?? []) yield view.id;
	// Stands for the settings of the sheet that the room has not got.
	if (stamp === 'settings') yield sheet;
	if (stamp === 'rules')
		yield* sheet.conditionalFormats.filter((format) => isLateFormat(format, sheet.name));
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
