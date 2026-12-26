// Which sheets a recalculation reached, for the Calculate event of their macros.
import type { EditSession, Worksheet } from 'ooxml-core/xlsx';

/** The most cells looked at for a formula; a sheet with more is taken to have been computed. */
const MAX_CELLS = 100_000;

export class CalculatedSheets {
	#calc: EditSession['calc'] | undefined;
	#generation = 0;
	/** Where the last edit left the engine. */
	#heard = 0;

	/** Counts from now on. */
	mark(session: EditSession | undefined): void {
		this.#calc = session?.calc;
		this.#generation = this.#calc?.generation() ?? 0;
		this.#heard = this.#generation;
	}

	/**
	 * Hears of an edit. One that `kept` every value is passed over, unless earlier edits are still
	 * to be announced: the engine refreshes what reads a format, while Excel computes nothing.
	 */
	note(session: EditSession | undefined, kept: boolean): void {
		const calc = session?.calc;
		if (!calc || calc !== this.#calc) return;
		const generation = calc.generation();
		if (kept && this.#heard === this.#generation) this.#generation = generation;
		this.#heard = generation;
	}

	/**
	 * The sheets with a formula computed since the last call, in tab order. The engine cannot name
	 * them after it started over: they count when cells `moved`, not when a sheet, a filter or a
	 * column width changed.
	 */
	take(session: EditSession | undefined, moved: boolean): Worksheet[] {
		const calc = this.#calc;
		const generation = this.#generation;
		if (!session || session.calc !== calc) {
			this.mark(session);
			return [];
		}
		// What is left of a paused calculation is announced with its end.
		if (session.calculation?.progress() || calc.generation() === generation) return [];
		const changed = calc.changedSince(generation);
		this.mark(session);
		if (!changed && !moved) return [];
		let budget = MAX_CELLS;
		return session.workbook.sheets.filter((sheet, index) => {
			const areas = changed?.filter((area) => area.sheet === index);
			if (areas && !areas.length) return false;
			for (const [row, cells] of sheet.rows) {
				if (--budget < 0) return true;
				const ranges = areas?.filter(({ range: r }) => row >= r.start.row && row <= r.end.row);
				if (ranges && !ranges.length) continue;
				for (const [col, cell] of cells) {
					if (--budget < 0) return true;
					if (
						cell.formula !== undefined &&
						(!ranges || ranges.some(({ range: r }) => col >= r.start.col && col <= r.end.col))
					)
						return true;
				}
			}
			return false;
		});
	}
}
