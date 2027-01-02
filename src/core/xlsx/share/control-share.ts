// Form controls as entries of a shared workbook: what the model has of a control, checked. The
// control part, the markup and a button's macro stay with the peer whose file has them; a control
// that came from someone else has none and is saved as a new one (`write/form-buttons.ts`). The
// state shown is the linked cell's, which travels with the cells.
import type { PartSpec } from '../collab/keyed';
import type { DrawingObject, FormControlObject } from '../model';
import { VML_CONTROL_TYPES } from '../read/form-button';
import {
	hasOnly,
	isAnchor,
	isFit,
	isNumber,
	isOneOf,
	isRecord,
	isReference,
	isWhole,
	sameJson,
} from './checks';
import { isXmlText } from './shape-grammar';

const isCount = (v: unknown): boolean => isWhole(v, -2_147_483_648, 2_147_483_647);
const isTrue = isOneOf(true);

/** What travels of a control besides its place and how it goes with the cells. */
const FIELDS: Partial<Record<keyof FormControlObject, (value: unknown) => boolean>> = {
	kind: isOneOf('formControl'),
	controlType: (v) => typeof v === 'string' && Object.hasOwn(VML_CONTROL_TYPES, v),
	name: (v) => isXmlText(v, 255),
	caption: (v) => isXmlText(v, 32_767),
	captionFont: (v) =>
		isRecord(v) &&
		hasOnly(v, { family: (f) => isXmlText(f, 64), sizePt: (size) => isNumber(size, 1, 409) }),
	printObject: isOneOf(false),
	linkedCell: isReference,
	listRange: isReference,
	checked: isOneOf('checked', 'mixed', 'unchecked'),
	firstButton: isTrue,
	horizontal: isTrue,
	selected: isCount,
	value: isCount,
	min: isCount,
	max: isCount,
	step: isCount,
	page: isCount,
	dropStyle: isOneOf('combo', 'comboedit', 'simple'),
};
const KEYS = Object.keys(FIELDS) as (keyof FormControlObject)[];

/** More controls than this on one sheet are not read from a room. */
const MAX_CONTROLS = 10_000;

type SharedControl = Pick<FormControlObject, 'kind' | 'anchor' | 'controlType'> &
	Partial<FormControlObject>;

const isSharedControl = (raw: unknown): raw is SharedControl => {
	if (!isRecord(raw)) return false;
	const { anchor, editAs, ...rest } = raw;
	return (
		isAnchor(anchor) &&
		(editAs === undefined || isFit(editAs)) &&
		anchor.to !== undefined &&
		rest.kind !== undefined &&
		rest.controlType !== undefined &&
		hasOnly(rest, FIELDS as Record<string, (value: unknown) => boolean>)
	);
};

export const isControl = (drawing: DrawingObject): drawing is FormControlObject =>
	drawing.kind === 'formControl';

function encode(control: FormControlObject): SharedControl | undefined {
	if (control.activeX) return undefined;
	const { from, to } = control.anchor;
	const steps = control.controlType === 'spin' || control.controlType === 'scroll';
	const out: Record<string, unknown> = {
		anchor: structuredClone({ from, to }),
		// Without a caption a save would take the name for it, and without a step Excel takes 0.
		caption: '',
		...(steps && { step: 1 }),
	};
	for (const key of KEYS) if (control[key] !== undefined) out[key] = structuredClone(control[key]);
	if (control.editAs) out.editAs = control.editAs;
	return isSharedControl(out) ? out : undefined;
}

/** As an earlier release encodes it, or a room opened in both would have each control twice. */
const plain = (raw: unknown): unknown => {
	if (!isRecord(raw)) return raw;
	const out: Record<string, unknown> = { anchor: raw.anchor, caption: '' };
	if (raw.step !== undefined) out.step = raw.step;
	for (const key of KEYS) if (raw[key] !== undefined) out[key] = raw[key];
	return out;
};

/** Ids above those a file has; a save gives each new control one of the file's own. */
let nextShapeId = 0x4000_0000;

const without = (control: SharedControl, ...keys: (keyof FormControlObject)[]): unknown => {
	const out: Partial<FormControlObject> = { ...control };
	for (const key of keys) delete out[key];
	return out;
};

export function controlSpec(): PartSpec<FormControlObject> {
	let left = MAX_CONTROLS;
	return {
		encode,
		plain,
		decode: (raw) =>
			left > 0 && isSharedControl(raw) && left--
				? { ...structuredClone(raw), shapeId: nextShapeId++, vmlOnly: true, sourceXml: '' }
				: undefined,
		natural: (raw) => (isRecord(raw) ? (raw.name as string | undefined) : undefined),
		adopt: (decoded, local) => {
			const before = local && encode(local);
			if (!before || local.controlType !== decoded.controlType) return;
			// An entry of an earlier release says nothing about how the control goes with the cells.
			if (local.editAs && !decoded.editAs) decoded.editAs = local.editAs;
			// The markup of the file can follow a move and other references; nothing else of a control can
			// be edited here, so another change makes it a new one, with the macro this peer has.
			const linked = (control: SharedControl): unknown[] => [
				without(control, 'anchor', 'linkedCell', 'listRange'),
				control.linkedCell === undefined,
				control.listRange === undefined,
			];
			const now = encode(decoded)!;
			if (sameJson(linked(before), linked(now))) {
				const { anchor, linkedCell, listRange } = decoded;
				Object.assign(decoded, local, {
					anchor,
					...(linkedCell !== undefined && { linkedCell }),
					...(listRange !== undefined && { listRange }),
				});
				if (local.vmlOnly === undefined) delete decoded.vmlOnly;
				if (!sameJson(before.anchor, anchor)) {
					delete decoded.legacyAnchor;
					decoded.moved = true;
				}
				if (linkedCell !== before.linkedCell || listRange !== before.listRange)
					decoded.edited = true;
			} else if (local.assignedMacro) decoded.assignedMacro = local.assignedMacro;
		},
		recall: true,
	};
}
