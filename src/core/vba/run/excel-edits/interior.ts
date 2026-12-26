// Range.Interior for whole rows and columns; the base host covers the areas it can visit.
import type { CellRange } from '../../../xlsx/address';
import { interiorMembers, interiorWriter } from '../excel/interior';
import type { VbaWorksheetPort } from '../office-excel';
import { formatEach, isLarge, open } from './edit';
import type { Members } from './members';

export const interior = (sheet: VbaWorksheetPort, areas: readonly CellRange[]): Members =>
	Object.fromEntries(
		interiorMembers.map((name) => [
			name,
			{
				let(value, _args, base) {
					const edit = open(sheet);
					if (!isLarge(edit, areas)) return base();
					const fill = interiorWriter(name, value);
					formatEach(edit, areas, (style) => ({ fill: fill(style.fill) }));
				},
			} satisfies Members[string],
		]),
	);
