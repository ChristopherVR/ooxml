/**
 * The inspector's field descriptor model: one framework-neutral description of
 * a Format pane section (its optional on/off toggle and its fields), written
 * once here and drawn by ONE generic field renderer per binding.
 *
 * A descriptor is generic over the value it edits (`T`, e.g. a `ShapeStyle` or
 * a `PptxElement`) and the patch a change produces (`P`, e.g. a
 * `Partial<ShapeStyle>`), so the same model serves every section. A binding
 * never reads or writes the model itself: it asks {@link resolveInspectorSections}
 * for the current views (labels, bounds, values) and turns a control event into
 * a patch with {@link inspectorFieldPatch} / {@link inspectorTogglePatch}.
 *
 * @module render/inspector/inspector-field-model
 */
import { otherTargetsOf } from './mixed-target';
import { describeRepeatedChoice } from './repeated-choice';

/**
 * What a field edits, which decides its control and how input is coerced:
 * - `number`, `length`: a number box, clamped to `min`/`max`.
 * - `angle`: a number box whose value wraps into `[0, 360)`.
 * - `percent`: a 0-100 slider, clamped.
 * - `color`: a colour picker; the value is a `#rrggbb` string.
 * - `select`: a drop-down of `options`.
 * - `toggle`: a checkbox.
 * - `gallery`: a grid of choices, each previewed on the field's picture with
 *   its option's CSS `previewFilter` (the artistic effects), or without a
 *   picture on its own `previewBackground` swatch (the gradient galleries).
 * - `text`: a text box (a multi-line one when the field is `multiline`); the
 *   value is the string as typed, an empty one included.
 */
export type InspectorFieldKind =
	| 'number'
	| 'length'
	| 'angle'
	| 'percent'
	| 'color'
	| 'select'
	| 'toggle'
	| 'text'
	| 'gallery';

/** The control a binding draws for a field kind. */
export type InspectorFieldControl =
	| 'number'
	| 'range'
	| 'color'
	| 'select'
	| 'checkbox'
	| 'text'
	| 'textarea'
	| 'gallery';

/** A value a field reads or a control reports. */
export type InspectorFieldValue = number | string | boolean;

/** One choice of a `select` field. */
export interface InspectorFieldOption {
	value: string;
	/** Translation key of the choice's label. */
	labelKey: string;
	/**
	 * A label shown as it is, for a choice that comes from the document (a
	 * slide title, a custom show name); wins over `labelKey`.
	 */
	label?: string;
	/** A `gallery` choice's CSS filter, applied to the field's preview picture. */
	previewFilter?: string;
	/**
	 * A `gallery` choice's own swatch, a CSS `background` (a gradient), painted
	 * when the field has no preview picture.
	 */
	previewBackground?: string;
	/**
	 * Parameters of `labelKey`, each a translation key translated first
	 * (`{ color: 'pptx.themeColor.accent1' }` for "Light Gradient - {{color}}").
	 */
	labelArgs?: Readonly<Record<string, string>>;
}

/** One editable field of a section. */
export interface InspectorFieldDescriptor<T, P> {
	/** Stable id within its section; what a change names. */
	id: string;
	kind: InspectorFieldKind;
	/** Translation key of the field's caption (also its accessible name). */
	labelKey: string;
	min?: number;
	max?: number;
	step?: number;
	/** Unit suffix a binding may show ("pt", "%", "°"). */
	unit?: string;
	/** Decimal places a numeric value is shown with (default 2, as PowerPoint's panes). */
	decimals?: number;
	/** Spans the full width of a two-column field grid. */
	wide?: boolean;
	/** `data-testid` of the control. */
	testId?: string;
	options?: readonly InspectorFieldOption[];
	/**
	 * The choices resolved at render time from the value the descriptors read
	 * (the deck's slides, its custom shows); wins over `options`.
	 */
	optionsOf?: (target: T) => readonly InspectorFieldOption[];
	/** The upper bound resolved at render time (a clip's live duration); wins over `max`. */
	maxOf?: (target: T) => number | undefined;
	/** A `gallery` field's preview picture (a URL), resolved from the target. */
	previewImageOf?: (target: T) => string | undefined;
	/** A `text` field takes several lines (a text area). */
	multiline?: boolean;
	/** Translation key of a `text` field's placeholder. */
	placeholderKey?: string;
	/** Hide the field for this value (the field is shown when absent). */
	visibleWhen?: (target: T) => boolean;
	/** The field's current value. */
	read: (target: T) => InspectorFieldValue;
	/** The patch that sets the field to an already coerced `value`. */
	write: (target: T, value: InspectorFieldValue) => P;
}

/** A section's on/off switch (Shadow, Glow, ...); its fields show only when on. */
export interface InspectorSectionToggle<T, P> {
	isOn: (target: T) => boolean;
	enable: (target: T) => P;
	disable: (target: T) => P;
	/** `data-testid` of the checkbox. */
	testId?: string;
}

/** A titled group of fields, optionally behind a toggle. */
export interface InspectorSectionDescriptor<T, P> {
	id: string;
	/**
	 * Translation key of the section title (the toggle's caption when
	 * toggleable). A section without a toggle may omit it to draw its fields
	 * untitled inside a pane that already heads them.
	 */
	labelKey?: string;
	/** Direct section title when it comes from the document. */
	label?: string;
	toggle?: InspectorSectionToggle<T, P>;
	fields: readonly InspectorFieldDescriptor<T, P>[];
}

/** What a binding draws for one field. */
export interface InspectorFieldView {
	id: string;
	kind: InspectorFieldKind;
	control: InspectorFieldControl;
	labelKey: string;
	/**
	 * Empty for a number box or drop-down whose targets disagree, and off for such a checkbox, so a
	 * click on it switches all of them on; leaving it so changes nothing.
	 */
	value: InspectorFieldValue;
	/** The targets of the control disagree on this value (`withOtherTargets`). */
	mixed: boolean;
	min?: number;
	max?: number;
	step?: number;
	unit?: string;
	wide: boolean;
	testId?: string;
	options?: readonly InspectorFieldOption[];
	/** Translation key of a text control's placeholder. */
	placeholderKey?: string;
	/** A gallery's preview picture. */
	previewImage?: string;
}

/** What a binding draws for one section. */
export interface InspectorSectionView {
	id: string;
	/** Absent for an untitled section (never for a toggleable one). */
	labelKey?: string;
	label?: string;
	/** The section has an on/off checkbox. */
	toggleable: boolean;
	/** The toggle is on (always `true` for a section without one). */
	on: boolean;
	/** The targets disagree on the toggle: draw its checkbox unchecked and indeterminate. */
	mixed: boolean;
	toggleTestId?: string;
	/** The visible fields; empty while a toggle is off. */
	fields: InspectorFieldView[];
}

const CONTROL_OF: Record<InspectorFieldKind, InspectorFieldControl> = {
	number: 'number',
	length: 'number',
	angle: 'number',
	percent: 'range',
	color: 'color',
	select: 'select',
	toggle: 'checkbox',
	text: 'text',
	gallery: 'gallery',
};

/** Display rounding for numeric values (two decimals unless the field says otherwise). */
function displayNumber(value: InspectorFieldValue, decimals = 2): InspectorFieldValue {
	if (typeof value !== 'number' || !Number.isFinite(value)) {
		return value;
	}
	const scale = 10 ** decimals;
	return Math.round(value * scale) / scale;
}

function fieldView<T, P>(field: InspectorFieldDescriptor<T, P>, target: T): InspectorFieldView {
	const control = field.kind === 'text' && field.multiline ? 'textarea' : CONTROL_OF[field.kind];
	const value = displayNumber(field.read(target), field.decimals);
	const mixed = otherTargetsOf(target).some(
		(other) => displayNumber(field.read(other), field.decimals) !== value,
	);
	const empty = control === 'number' || control === 'select' ? '' : value;
	const view: InspectorFieldView = {
		id: field.id,
		kind: field.kind,
		control,
		labelKey: field.labelKey,
		value: mixed ? (control === 'checkbox' ? false : empty) : value,
		mixed,
		wide: field.wide === true,
	};
	if (field.kind === 'percent') {
		view.min = field.min ?? 0;
		view.max = field.max ?? 100;
	} else {
		if (field.min !== undefined) view.min = field.min;
		const max = field.maxOf?.(target) ?? field.max;
		if (max !== undefined) view.max = max;
	}
	if (field.step !== undefined) view.step = field.step;
	if (field.unit !== undefined) view.unit = field.unit;
	if (field.testId !== undefined) view.testId = field.testId;
	const options = field.optionsOf?.(target) ?? field.options;
	if (options !== undefined) view.options = options;
	if (field.placeholderKey !== undefined) view.placeholderKey = field.placeholderKey;
	const previewImage = field.previewImageOf?.(target);
	if (previewImage !== undefined) view.previewImage = previewImage;
	return view;
}

/** Resolve the sections' current views for `target`. */
export function resolveInspectorSections<T, P>(
	sections: readonly InspectorSectionDescriptor<T, P>[],
	target: T,
): InspectorSectionView[] {
	return sections.map((section) => {
		const on = section.toggle ? section.toggle.isOn(target) : true;
		const mixed = otherTargetsOf(target).some(
			(other) => section.toggle !== undefined && section.toggle.isOn(other) !== on,
		);
		const view: InspectorSectionView = {
			id: section.id,
			toggleable: section.toggle !== undefined,
			on,
			mixed,
			fields: on
				? section.fields
						.filter((field) => field.visibleWhen?.(target) ?? true)
						.map((field) => fieldView(field, target))
				: [],
		};
		if (section.labelKey !== undefined) view.labelKey = section.labelKey;
		if (section.label !== undefined) view.label = section.label;
		if (section.toggle?.testId !== undefined) view.toggleTestId = section.toggle.testId;
		return view;
	});
}

/**
 * Coerce a raw control value (an input's string, a checkbox's boolean) for
 * `field`: numbers are parsed and clamped (angles wrap), toggles become
 * booleans, colours and choices stay strings. `undefined` when the input is
 * not a usable value (an empty or non-numeric box), so nothing is written.
 */
export function coerceInspectorFieldValue<T, P>(
	field: InspectorFieldDescriptor<T, P>,
	raw: InspectorFieldValue,
	target?: T,
): InspectorFieldValue | undefined {
	switch (field.kind) {
		case 'toggle':
			return typeof raw === 'boolean' ? raw : raw === 'true';
		case 'text':
			return String(raw);
		case 'color':
		case 'gallery':
		case 'select': {
			const text = String(raw).trim();
			return text.length > 0 ? text : undefined;
		}
		default: {
			if (typeof raw === 'string' && raw.trim() === '') {
				return undefined;
			}
			const n = typeof raw === 'number' ? raw : Number(raw);
			if (!Number.isFinite(n)) {
				return undefined;
			}
			if (field.kind === 'angle') {
				return ((n % 360) + 360) % 360;
			}
			const lo = field.min ?? (field.kind === 'percent' ? 0 : -Infinity);
			const liveMax = target !== undefined ? field.maxOf?.(target) : undefined;
			const hi = liveMax ?? field.max ?? (field.kind === 'percent' ? 100 : Infinity);
			return Math.max(lo, Math.min(hi, n));
		}
	}
}

function findSection<T, P>(
	sections: readonly InspectorSectionDescriptor<T, P>[],
	sectionId: string,
): InspectorSectionDescriptor<T, P> | undefined {
	return sections.find((section) => section.id === sectionId);
}

/**
 * The patch for a control change: `raw` is the control's value. `undefined`
 * when the section or field is unknown or the input is unusable.
 */
export function inspectorFieldPatch<T, P>(
	sections: readonly InspectorSectionDescriptor<T, P>[],
	sectionId: string,
	fieldId: string,
	target: T,
	raw: InspectorFieldValue,
): P | undefined {
	const field = findSection(sections, sectionId)?.fields.find((f) => f.id === fieldId);
	if (!field) {
		return undefined;
	}
	const value = coerceInspectorFieldValue(field, raw, target);
	return value === undefined
		? undefined
		: describeRepeatedChoice(target, field.write(target, value), () =>
				field.write(target, anotherValue(field, value, target)),
			);
}

/** A value of `field` other than `value`. */
function anotherValue<T, P>(
	field: InspectorFieldDescriptor<T, P>,
	value: InspectorFieldValue,
	target: T,
): InspectorFieldValue {
	if (typeof value !== 'string') {
		return typeof value === 'boolean' ? !value : value + 1;
	}
	const options = field.optionsOf?.(target) ?? field.options;
	const other = options?.find((option) => option.value !== value)?.value;
	return other ?? (value === '#000000' ? '#ffffff' : '#000000');
}

/** The patch for switching a section's toggle; `undefined` without one. */
export function inspectorTogglePatch<T, P>(
	sections: readonly InspectorSectionDescriptor<T, P>[],
	sectionId: string,
	target: T,
	on: boolean,
): P | undefined {
	const toggle = findSection(sections, sectionId)?.toggle;
	if (!toggle) {
		return undefined;
	}
	const write = (state: boolean) => (state ? toggle.enable(target) : toggle.disable(target));
	return describeRepeatedChoice(target, write(on), () => write(!on));
}
