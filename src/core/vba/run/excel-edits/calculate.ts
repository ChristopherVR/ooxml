// The Calculate event of the sheets whose formulas a macro's edits computed.
import type { ExcelBookInput } from '../excel-book';
import type { excelEvents } from '../excel-events';
import type { VbaHostObjects } from '../host-objects';

export function raiseCalculate(
	objects: VbaHostObjects,
	input: ExcelBookInput,
	events: ReturnType<typeof excelEvents>,
): void {
	const computed = input.calculated;
	if (!computed) return;
	let shifted = false;
	objects.settle = (later) => {
		if (later) {
			shifted = true;
			return;
		}
		const moved = shifted;
		shifted = false;
		if (!events.enabled || !objects.expects('calculate')) return;
		for (const identity of computed(moved)) {
			const sheet = input.sheets().find((s) => (s.identity ?? s) === identity);
			if (sheet) events.emit(sheet, 'Calculate');
		}
	};
}
