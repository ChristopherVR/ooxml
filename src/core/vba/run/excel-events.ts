import type { CellRange } from '../../xlsx/address';
import { sameRange } from '../../xlsx/edit/range-math';
import { unionAreas } from './excel-areas';
import type { VbaHostObjects } from './host-objects';
import type { VbaWorksheetPort } from './office-excel';
import type { VbaHostEvent } from './protocol';
import type { VbaWireObject, VbaWireValue } from './wire';

/** Explicit workbook commands, with a fresh ByRef Cancel for each attempt. */
export type VbaWorkbookEvent =
	| { readonly kind: 'BeforeSave'; readonly saveAsUI: boolean }
	| { readonly kind: 'AfterSave'; readonly success: boolean }
	| { readonly kind: 'BeforeClose' };

/** An editor action on the worksheet identified by its port or stable identity. */
export type VbaWorksheetEvent =
	| {
			/** The `Before` events ask: a handler that sets Cancel keeps the editor from acting. */
			readonly kind: 'Change' | 'SelectionChange' | 'BeforeDoubleClick' | 'BeforeRightClick';
			readonly sheet: object;
			readonly areas: readonly CellRange[];
	  }
	| {
			readonly kind: 'Activate' | 'Deactivate' | 'Calculate' | 'NewSheet';
			readonly sheet: object;
	  };

/**
 * `Application.EnableEvents`, which Excel keeps for the application and not for one workbook. A
 * host that runs the macros of several workbooks gives them all the same object.
 */
export interface ExcelApplicationState {
	enableEvents: boolean;
}

export function excelEvents(
	objects: VbaHostObjects,
	input: {
		sheets(): readonly VbaWorksheetPort[];
		activeSheet(): number;
		selection?(activeCell: boolean): CellRange | readonly CellRange[] | undefined;
		application?: ExcelApplicationState;
	},
	workbook: () => VbaWireObject,
	worksheet: (sheet: VbaWorksheetPort) => VbaWireObject,
	multiple: (sheet: VbaWorksheetPort, areas: readonly CellRange[]) => VbaWireObject,
) {
	const state = input.application ?? { enableEvents: true };
	// In a running macro the events travel with the current host reply. An editor
	// action has its own list so it never consumes the reply to an unrelated call.
	function emit(
		sheet: VbaWorksheetPort,
		kind: VbaWorksheetEvent['kind'],
		areas?: readonly CellRange[],
		out?: VbaHostEvent[],
	) {
		if (!state.enableEvents) return;
		const owner = () => worksheet(sheet);
		let target: VbaWireObject | undefined;
		const args = (): VbaWireValue[] =>
			areas
				? [
						(target ??= multiple(sheet, areas)),
						...(kind.startsWith('B') ? [{ t: 'boolean', v: false } as const] : []),
					]
				: [];
		// A new sheet has no handlers of its own yet, and its event is the workbook's.
		const added = kind === 'NewSheet';
		if (sheet.codeName && !added) objects.notify(owner, kind, args, out);
		objects.notify(workbook, added ? kind : 'Sheet' + kind, () => [owner(), ...args()], out);
	}
	const selection = () => {
		const picked = input.selection?.(false);
		return picked && ('start' in picked ? [picked] : picked);
	};
	return {
		get enabled() {
			return state.enableEvents;
		},
		set enabled(value: boolean) {
			state.enableEvents = value;
		},
		emit,
		/** Excel computes a value before it raises Change, and moved cells after it (`moved`). */
		changed(sheet: VbaWorksheetPort, areas: readonly CellRange[], moved?: boolean) {
			objects.settle?.(moved);
			emit(sheet, 'Change', areas);
		},
		select(sheet: VbaWorksheetPort, apply: () => void, areas: readonly CellRange[]) {
			if (!state.enableEvents || !objects.watching) return apply();
			const before = selection();
			apply();
			if (!state.enableEvents) return;
			const after = selection() ?? areas;
			if (
				before &&
				before.length === after.length &&
				before.every((r, i) => sameRange(r, after[i]!))
			)
				return;
			if (after.length) emit(sheet, 'SelectionChange', unionAreas(after));
		},
		switchSheet(apply: () => void) {
			if (!state.enableEvents || !objects.watching) return apply();
			const index = input.activeSheet();
			const before = input.sheets()[index];
			apply();
			if (!state.enableEvents) return;
			const next = input.activeSheet();
			const sheets = input.sheets();
			const after = sheets[next];
			// A sheet added in front keeps the index. Ports without an identity may be made anew.
			if (index === next && !(before?.identity && after?.identity)) return;
			if (before && after && (before.identity ?? before) === (after.identity ?? after)) return;
			// Nothing can be read of a sheet that was deleted, so its handlers stay quiet.
			const left = before?.identity;
			if (before && (!left || sheets.some(({ identity }) => identity === left)))
				emit(before, 'Deactivate');
			if (after) emit(after, 'Activate');
		},
		workbookEvents(action: VbaWorkbookEvent): readonly VbaHostEvent[] {
			if (!state.enableEvents || !objects.watching) return [];
			const out: VbaHostEvent[] = [];
			objects.notify(
				workbook,
				action.kind,
				() => {
					const cancel = { t: 'boolean', v: false } as const;
					switch (action.kind) {
						case 'BeforeSave':
							return [{ t: 'boolean', v: action.saveAsUI }, cancel];
						case 'AfterSave':
							return [{ t: 'boolean', v: action.success }];
						case 'BeforeClose':
							return [cancel];
					}
				},
				out,
			);
			return out;
		},
		worksheetEvents(action: VbaWorksheetEvent): readonly VbaHostEvent[] {
			if (!state.enableEvents || !objects.watching) return [];
			const sheet = input.sheets().find((s) => (s.identity ?? s) === action.sheet);
			if (!sheet || ('areas' in action && !action.areas.length)) return [];
			const out: VbaHostEvent[] = [];
			emit(sheet, action.kind, 'areas' in action ? unionAreas(action.areas) : undefined, out);
			return out;
		},
	};
}
