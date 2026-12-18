import { attachState, createStateStore } from 'ooxml-ui/bindings';
import { deferredHandle, EDITOR_CONTRACT, mountEditorSurface, type SurfaceOptions } from './index';
import type {
	SpreadsheetBlockActionId,
	SpreadsheetBlockAvailability,
	SpreadsheetBlockFailureCode,
	SpreadsheetBlockResult,
	SpreadsheetToolbarProps,
	XlsxCollaborationState,
} from 'xlsx-web-component';

export type BuildingBlockOptions = SurfaceOptions;
export interface BuildingBlockState {
	toolbarProps: SpreadsheetToolbarProps | null;
	loading: boolean;
	error: Error | null;
	mode: 'view' | 'edit';
	/** Unsaved changes since the last load, save or `markClean()`. */
	dirty: boolean;
	/** The selection as A1 text. */
	selection: string;
	/** Sharing state of the open workbook. */
	collaboration: XlsxCollaborationState;
	/** The validation message of the cell edit in progress, or null. */
	editError: string | null;
	/** Which actions can run now and, for each that cannot, the reason code; null before mount. */
	availability: SpreadsheetBlockAvailability | null;
}
export const OFF_COLLABORATION: XlsxCollaborationState = Object.freeze({
	active: false,
	roomId: undefined,
	status: 'off',
	synced: false,
	people: [],
});
/** The reactive values every framework returns next to `toolbarProps`, derived from them. */
export function derivedBlockState(
	props: SpreadsheetToolbarProps | null,
): Pick<
	BuildingBlockState,
	'dirty' | 'selection' | 'collaboration' | 'editError' | 'availability'
> {
	return {
		dirty: props?.dirty ?? false,
		selection: props?.selection ?? '',
		collaboration: props?.collaboration ?? OFF_COLLABORATION,
		editError: props?.editError ?? null,
		availability: props?.availability ?? null,
	};
}

/**
 * Runs a building-block action and says why it did not: the availability reason when it cannot run
 * now, `edit-invalid` when a cell edit in progress refused to commit, `unavailable` otherwise.
 */
export async function runBlockAction(
	props: SpreadsheetToolbarProps,
	id: SpreadsheetBlockActionId,
	run: () => boolean | Promise<boolean>,
): Promise<SpreadsheetBlockResult> {
	const state = props.availability[id];
	if (!state.available) return { ok: false, code: state.reason ?? 'unavailable' };
	if (await run()) return { ok: true };
	return { ok: false, code: props.editing ? 'edit-invalid' : 'unavailable' };
}
/** Framework-neutral engine ownership. Framework adapters own their reactive state and lifecycle. */
export function createBuildingBlockSession(changed: (state: BuildingBlockState) => void) {
	let currentHost: HTMLElement | null = null;
	let binding: ReturnType<typeof mountEditorSurface> | undefined;
	let stop: (() => void) | undefined;
	let options: BuildingBlockOptions = {};
	let error: Error | null = null;
	let wasLoading = false;
	// The store a component's handle carries too: the state, collaboration and assistant hooks follow
	// the canvas through mount, unmount and remount with it.
	const store = createStateStore(EDITOR_CONTRACT.state!);
	const handle = attachState(
		deferredHandle(() => binding),
		store,
	);
	const refresh = () => {
		const loading = binding?.element.loading ?? false;
		if (loading && !wasLoading) error = null;
		wasLoading = loading;
		const toolbarProps = binding?.getToolbarProps() ?? null;
		changed({
			toolbarProps,
			loading: binding?.element.loading ?? false,
			error,
			mode: options.canEdit !== true || options.readOnly ? 'view' : 'edit',
			...derivedBlockState(toolbarProps),
		});
	};
	const effective = (): BuildingBlockOptions => ({
		...options,
		onWorkbookError: (cause) => {
			error = cause;
			wasLoading = binding?.element.loading ?? false;
			refresh();
			options.onWorkbookError?.(cause);
		},
	});
	const unmount = () => {
		currentHost = null;
		stop?.();
		stop = undefined;
		const last = binding;
		binding = undefined;
		// Before the editor leaves its room, so a join is kept for the next canvas.
		store.detach();
		last?.destroy();
		refresh();
	};
	return {
		handle,
		mount(host: HTMLElement | null) {
			if (host && host === currentHost) return;
			unmount();
			if (!host) return;
			error = null;
			binding = mountEditorSurface(host, effective());
			currentHost = host;
			stop = binding.subscribe(refresh);
			store.attach(binding.element);
			refresh();
		},
		update(next: BuildingBlockOptions) {
			if (
				next.workbook !== options.workbook ||
				next.bytes !== options.bytes ||
				next.src !== options.src
			)
				error = null;
			options = next;
			binding?.update(effective());
			refresh();
		},
		destroy: unmount,
	};
}
export const emptyBuildingBlockState = (): BuildingBlockState => ({
	toolbarProps: null,
	loading: false,
	error: null,
	mode: 'view',
	...derivedBlockState(null),
});
export interface ToolbarButtonModel {
	kind: 'button';
	id: string;
	label: string;
	/** true or false, or null for a mixed selection. */
	pressed: boolean | null;
	disabled: boolean;
	/** Why the control is disabled (`read-only`, `protected`, `nothing-to-undo`, ...); undefined when enabled. */
	reason: SpreadsheetBlockFailureCode | undefined;
	run: () => Promise<boolean>;
}
export interface ToolbarSelectModel {
	kind: 'select';
	id: string;
	label: string;
	/** The current value; '' when the selection is mixed. */
	value: string;
	disabled: boolean;
	reason: SpreadsheetBlockFailureCode | undefined;
	options: { value: string; label: string }[];
	change: (value: string) => Promise<boolean>;
}
export type ToolbarItemModel = ToolbarButtonModel | ToolbarSelectModel;
const withCurrent = (options: { value: string; label: string }[], current: string | null) => {
	if (current === null) return [{ value: '', label: '' }, ...options];
	return options.some((o) => o.value === current)
		? options
		: [{ value: current, label: current }, ...options];
};
/** Every control the props support, in display order, for a framework to map onto its template. */
export function toolbarModel(p: SpreadsheetToolbarProps): ToolbarItemModel[] {
	const label = (key: string) => p.labels[key] ?? key;
	const can = (flag: boolean) => !p.canEdit || !flag;
	// Older ooxml-ui releases have no availability; a disabled control then reports no reason.
	const reasonOf = (action: SpreadsheetBlockActionId, disabled: boolean) =>
		disabled
			? (p.availability?.[action]?.reason ?? (p.canEdit ? 'unavailable' : 'read-only'))
			: undefined;
	const button = (
		id: string,
		action: SpreadsheetBlockActionId,
		text: string,
		pressed: boolean | null,
		disabled: boolean,
		run: () => Promise<boolean>,
	): ToolbarButtonModel => ({
		kind: 'button',
		id,
		label: text,
		pressed,
		disabled,
		reason: reasonOf(action, disabled),
		run,
	});
	return [
		button('undo', 'undo', label('Undo'), false, !p.enabled.undo, p.onUndo),
		button('redo', 'redo', label('Redo'), false, !p.enabled.redo, p.onRedo),
		{
			kind: 'select',
			id: 'fontFamily',
			label: label('Font'),
			value: p.fontFamily ?? '',
			disabled: can(p.enabled.fontFamily),
			reason: reasonOf('fontFamily', can(p.enabled.fontFamily)),
			options: withCurrent(
				p.options.fontFamilies.map((f) => ({ value: f, label: f })),
				p.fontFamily,
			),
			change: (value) => p.onFontFamilyChange(value),
		},
		{
			kind: 'select',
			id: 'fontSize',
			label: label('Font Size'),
			value: p.fontSize === null ? '' : String(p.fontSize),
			disabled: can(p.enabled.fontSize),
			reason: reasonOf('fontSize', can(p.enabled.fontSize)),
			options: withCurrent(
				p.options.fontSizes.map((n) => ({ value: String(n), label: String(n) })),
				p.fontSize === null ? null : String(p.fontSize),
			),
			change: (value) => p.onFontSizeChange(Number(value)),
		},
		button('bold', 'bold', label('Bold'), p.bold, can(p.enabled.bold), p.onBold),
		button('italic', 'italic', label('Italic'), p.italic, can(p.enabled.italic), p.onItalic),
		button(
			'underline',
			'underline',
			label('Underline'),
			p.underline,
			can(p.enabled.underline),
			p.onUnderline,
		),
		...p.options.alignments.map((a) =>
			button(
				`align-${a.value}`,
				'alignment',
				a.label,
				p.alignment === null ? null : p.alignment === a.value,
				can(p.enabled.alignment),
				() => p.onAlignmentChange(a.value),
			),
		),
		{
			kind: 'select',
			id: 'numberFormat',
			label: label('Number Format'),
			value: p.numberFormat ?? '',
			disabled: can(p.enabled.numberFormat),
			reason: reasonOf('numberFormat', can(p.enabled.numberFormat)),
			options: withCurrent(p.options.numberFormats, p.numberFormat),
			change: (value) => p.onNumberFormatChange(value),
		},
	];
}
/** Reflects a control's disabled reason as `data-reason`, for styling and tooltips. */
export function reflectReason(control: Element, reason: SpreadsheetBlockFailureCode | undefined) {
	if (reason) control.setAttribute('data-reason', reason);
	else control.removeAttribute('data-reason');
}
export function selectReference(p: SpreadsheetToolbarProps, value: string): boolean {
	try {
		return p.onSelect(value);
	} catch {
		return false;
	}
}
export type {
	SpreadsheetBlockActionId,
	SpreadsheetBlockActionState,
	SpreadsheetBlockAvailability,
	SpreadsheetBlockFailureCode,
	SpreadsheetBlockResult,
	SpreadsheetToolbarProps,
} from 'xlsx-web-component';
