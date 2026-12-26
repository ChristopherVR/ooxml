// What lasts for one run of a macro: the cells it copied and the switches it turned off. Nothing
// of it reaches the system clipboard or the next run.
import type { CellRange } from '../../../xlsx/address';
import type { VbaWorksheetPort } from '../office-excel';

export interface Copied {
	readonly cut: boolean;
	readonly sheet: VbaWorksheetPort;
	readonly areas: readonly CellRange[];
	/** Stops watching the workbook for changes that end the copy. */
	readonly release: () => void;
}

export interface RunState {
	copied?: Copied | undefined;
	alerts: boolean;
	updating: boolean;
}

export function runStates() {
	const states = new WeakMap<AbortSignal, RunState>();
	const outside: RunState = { alerts: true, updating: true };
	return (run: AbortSignal | undefined): RunState => {
		if (!run) return outside;
		let state = states.get(run);
		if (!state) {
			const made: RunState = { alerts: true, updating: true };
			state = made;
			states.set(run, made);
			run.addEventListener('abort', () => release(made), { once: true });
		}
		return state;
	};
}

export function release(state: RunState): void {
	state.copied?.release();
	state.copied = undefined;
}
