// Why each building-block action can or cannot run now, as codes a host renders in its own
// language (the PowerPoint building blocks report the same shape). The facts are read from the
// editor; the order of the checks is decided here once, so every binding shows the same reason.
import { sheetLocked } from 'ooxml-core/xlsx/ui';
import type { EditorCore } from './editor-core';
import { canEditNow } from './host-workflows';
import type { SurfaceActionName, SurfaceHostActions } from './surface-actions';
import { workflowAvailable } from './host-open';

/** Why a building-block action is not available, or why an operation did not run. */
export type SpreadsheetBlockFailureCode =
	/** Not connected, no workbook open, or a file is still loading. */
	| 'not-ready'
	/** The workbook is read-only (Viewing, a `viewer` role, a read-only file or `capabilities.edit`). */
	| 'read-only'
	/** Sheet protection forbids it on the active sheet. */
	| 'protected'
	/** The host hid the command (`hiddenActions` or `customization`). */
	| 'hidden'
	| 'nothing-to-undo'
	| 'nothing-to-redo'
	/** The workflow needs a host callback (`onOpenFormatCells`, ...) that was not passed. */
	| 'no-host-action'
	/** The cell edit in progress failed validation, so the action was refused. */
	| 'edit-invalid'
	/** Not possible here for another reason (the selection or the command does not allow it). */
	| 'unavailable';

export interface SpreadsheetBlockActionState {
	/** The action would run now; when false, `reason` says why. */
	available: boolean;
	reason?: SpreadsheetBlockFailureCode;
}

export type SpreadsheetBlockResult =
	| { ok: true }
	| { ok: false; code: SpreadsheetBlockFailureCode };

/** Ribbon commands behind the toolbar actions. */
const COMMANDS = {
	undo: 'edit.undo',
	redo: 'edit.redo',
	bold: 'home.bold',
	italic: 'home.italic',
	underline: 'home.underline',
	fontFamily: 'home.font-name',
	fontSize: 'home.font-size',
	alignment: 'home.align-left',
	numberFormat: 'home.number-format',
} as const;

/** Host workflows: available when the host passed the callback (and, for edits, can edit now). */
const WORKFLOWS = {
	openShareDialog: 'onOpenShareDialog',
	settings: 'onOpenSettings',
	formatCells: 'onOpenFormatCells',
	findReplace: 'onOpenFindReplace',
	insertFunction: 'onOpenInsertFunction',
} as const satisfies Record<string, SurfaceActionName>;

/** Host callbacks that replace a built-in UI: available while connected with the callback passed. */
const HOST_CALLBACKS = {
	validationAlert: 'onOpenValidationAlert',
	contextMenu: 'onContextMenu',
} as const satisfies Record<string, keyof SurfaceHostActions>;

/** Operations that run without a host callback. */
const OPERATIONS = ['find', 'replace', 'applyFormatCells', 'insertFunctionCall'] as const;

export type SpreadsheetBlockActionId =
	| keyof typeof COMMANDS
	| keyof typeof WORKFLOWS
	| keyof typeof HOST_CALLBACKS
	| (typeof OPERATIONS)[number];

export type SpreadsheetBlockAvailability = Record<
	SpreadsheetBlockActionId,
	SpreadsheetBlockActionState
>;

const ok: SpreadsheetBlockActionState = Object.freeze({ available: true });

/**
 * The availability of every building-block action, keyed like `getToolbarProps().enabled`:
 * `available` always equals that flag, and `reason` says why it is false.
 */
export function spreadsheetBlockAvailability(core: EditorCore): SpreadsheetBlockAvailability {
	const connected = core.host.isConnected;
	const ready = Boolean(connected && core.session && !core.loading);
	const protectedSheet = () => sheetLocked(core.ctx, 'formatCells');
	/** The first reason that holds, for an action that is not available. */
	const why = (
		hidden: boolean,
		editing: boolean,
		last: SpreadsheetBlockFailureCode,
	): SpreadsheetBlockFailureCode =>
		!ready
			? 'not-ready'
			: hidden
				? 'hidden'
				: editing && core.readOnly
					? 'read-only'
					: editing && last === 'unavailable' && protectedSheet()
						? 'protected'
						: last;
	const state = (
		available: boolean,
		reason: () => SpreadsheetBlockFailureCode,
	): SpreadsheetBlockActionState => (available ? ok : { available: false, reason: reason() });
	const command = (
		id: keyof typeof COMMANDS,
		last: SpreadsheetBlockFailureCode = 'unavailable',
	): SpreadsheetBlockActionState => {
		const name = COMMANDS[id];
		return state(core.commands.isEnabled(name), () => why(core.isHidden(name), true, last));
	};
	const editable = canEditNow(core);
	const result = {
		undo: command('undo', 'nothing-to-undo'),
		redo: command('redo', 'nothing-to-redo'),
		bold: command('bold'),
		italic: command('italic'),
		underline: command('underline'),
		fontFamily: command('fontFamily'),
		fontSize: command('fontSize'),
		alignment: command('alignment'),
		numberFormat: command('numberFormat'),
		find: state(ready, () => 'not-ready'),
		replace: state(editable, () => why(false, true, 'unavailable')),
		insertFunctionCall: state(editable, () => why(false, true, 'unavailable')),
		applyFormatCells: state(editable && !protectedSheet(), () => why(false, true, 'protected')),
	} as SpreadsheetBlockAvailability;
	for (const [id, name] of Object.entries(WORKFLOWS) as [
		keyof typeof WORKFLOWS,
		SurfaceActionName,
	][]) {
		result[id] = state(workflowAvailable(core, name), () =>
			!connected
				? 'not-ready'
				: !core.surfaceActions[name]
					? 'no-host-action'
					: why(false, true, 'unavailable'),
		);
	}
	for (const [id, name] of Object.entries(HOST_CALLBACKS) as [
		keyof typeof HOST_CALLBACKS,
		keyof SurfaceHostActions,
	][])
		result[id] = state(Boolean(connected && core.surfaceActions[name]), () =>
			connected ? 'no-host-action' : 'not-ready',
		);
	return result;
}
