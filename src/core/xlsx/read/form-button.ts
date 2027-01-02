import { TWIPS_PER_POINT } from '../../units/constants';
import { NS, children, first, relAttr } from '../../xml/index';
import { decodeXstring } from '../../xml/xstring';
import type { FormControlObject } from '../model';
import type { FormControlType } from '../model-shapes';
import { isWorkbookTooLargeError, parseReadOnlyDataXml } from './limits';
import { NoteBoxes } from './note-box';

/** Longest text kept of an assignment that is no local procedure. */
const MAX_SAVED_MACRO = 1024;

/** The text kept of a saved assignment, to compare its copies. */
export const savedText = (raw: string): string => raw.trim().slice(0, MAX_SAVED_MACRO);

/** A local procedure or Module.Procedure. The [0] qualifier denotes this book.
 * Keep expressions, external links and conflicting representations inert. */
export function buttonAssignment(raw: string): string | null {
	const name = raw.trim().replace(/^\[0\]!/, '');
	return name.length <= 511 && /^[\p{L}_][\p{L}\p{N}_]*(?:\.[\p{L}_][\p{L}\p{N}_]*)?$/u.test(name)
		? name
		: null;
}

export function combineAssignment(
	previous: string | null | undefined,
	raw: string | null,
): string | null {
	const current = raw && buttonAssignment(raw);
	return previous === undefined || previous?.toLowerCase() === current?.toLowerCase()
		? current || null
		: null;
}

export const VML_CONTROL_TYPES = {
	checkbox: 'Checkbox',
	radio: 'Radio',
	dropdown: 'Drop',
	list: 'List',
	button: 'Button',
	spin: 'Spin',
	scroll: 'Scroll',
	groupBox: 'GBox',
	label: 'Label',
	edit: 'Edit',
} as const;

const types = new Map(
	Object.entries(VML_CONTROL_TYPES).map(
		([kind, name]) => [name.toLowerCase(), kind as FormControlType] as const,
	),
);

export const formControlType = (name: string): FormControlType =>
	types.get(name.toLowerCase()) ?? 'other';

export const VML_CONTROL_NUMBERS = [
	['selected', 'Sel'],
	['value', 'Val'],
	['min', 'Min'],
	['max', 'Max'],
	['step', 'Inc'],
	['page', 'Page'],
] as const;

interface LegacyControl {
	id: number;
	anchor: string;
	caption: string;
	/** The name in the shape's `id`, where it has one of its own. */
	name?: string;
	captionFont?: NonNullable<FormControlObject['captionFont']>;
	assignment?: string | null;
	/** The one saved text of an assignment that is no local procedure. */
	savedMacro?: string;
	noPrint: boolean;
	state: Pick<
		FormControlObject,
		| 'controlType'
		| 'checked'
		| 'selected'
		| 'value'
		| 'min'
		| 'max'
		| 'step'
		| 'page'
		| 'firstButton'
		| 'horizontal'
		| 'dropStyle'
		| 'linkedCell'
		| 'listRange'
		| 'editAs'
	>;
}

function readState(data: Element, controlType: FormControlType): LegacyControl['state'] {
	const value = (name: string) => first(data, name, NS.xv)?.textContent?.trim();
	const on = (name: string) => /^(?:true|t|1|)$/i.test(value(name) ?? 'false');
	const state: LegacyControl['state'] = { controlType };
	const linkedCell = value('FmlaLink');
	const listRange = value('FmlaRange');
	if (linkedCell) state.linkedCell = linkedCell;
	if (listRange) state.listRange = listRange;
	if (controlType === 'checkbox' || controlType === 'radio') {
		const checked = value('Checked');
		state.checked = checked === '2' ? 'mixed' : checked === '1' ? 'checked' : 'unchecked';
	}
	if (on('FirstButton')) state.firstButton = true;
	if (on('Horiz')) state.horizontal = true;
	// Excel writes these for what a control does not do ([MS-OI29500] 2.1.1881).
	if (on('MoveWithCells')) state.editAs = 'absolute';
	else if (on('SizeWithCells')) state.editAs = 'oneCell';
	const style = value('DropStyle')?.toLowerCase();
	if (style) state.dropStyle = style;
	for (const [key, tag] of VML_CONTROL_NUMBERS) {
		const raw = value(tag);
		if (raw && /^-?\d{1,10}$/.test(raw)) state[key] = Number(raw);
	}
	return state;
}

/** Read actions only from the shape's own ClientData. Duplicate ids cannot bind a control. */
export function legacyFormControls(vml: string, maxElements?: number) {
	const controls = new Map<number, LegacyControl | null>();
	const pictures = new Map<number, { anchor: string; id: string; name: string }>();
	const notes = new NoteBoxes();
	let incomplete = false;
	try {
		const doc = parseReadOnlyDataXml(vml, 'XLSX form controls', maxElements);
		for (const shape of Array.from(doc.getElementsByTagNameNS(NS.v, 'shape'))) {
			const data = first(shape, 'ClientData', NS.xv);
			const name = data?.getAttribute('ObjectType');
			if (!data) continue;
			if (name === 'Note') {
				notes.read(shape, data);
				continue;
			}
			const controlType = formControlType(name ?? '');
			const spid = shape.getAttributeNS(NS.o, 'spid') || shape.getAttribute('id');
			const id = Number(/^_x0000_s(\d+)$/.exec(spid ?? '')?.[1]);
			if (
				name === 'Pict' &&
				Number.isSafeInteger(id) &&
				id > 0 &&
				!controls.has(id) &&
				children(shape, 'ClientData', NS.xv).length === 1
			) {
				const image = first(shape, 'imagedata', NS.v);
				const link = image?.getAttributeNS(NS.o, 'relid') || relAttr(image, 'id');
				controls.set(id, null);
				if (link)
					pictures.set(id, {
						anchor: first(data, 'Anchor', NS.xv)?.textContent ?? '',
						id: link,
						name: shape.getAttribute('id') ?? '',
					});
				else incomplete = true;
				continue;
			}
			if (
				controlType === 'other' ||
				!Number.isSafeInteger(id) ||
				id <= 0 ||
				controls.has(id) ||
				children(shape, 'ClientData', NS.xv).length !== 1
			) {
				incomplete = true;
				pictures.delete(id);
				controls.set(id, null);
				continue;
			}
			const control: LegacyControl = {
				id,
				state: readState(data, controlType),
				anchor: first(data, 'Anchor', NS.xv)?.textContent ?? '',
				caption: first(shape, 'textbox', NS.v)?.textContent?.trim() ?? '',
				noPrint: /^(false|0)$/i.test(first(data, 'PrintObject', NS.xv)?.textContent?.trim() ?? ''),
			};
			const ownId = shape.getAttribute('id');
			if (ownId && ownId !== spid) control.name = decodeXstring(ownId);
			const font = shape.getElementsByTagName('font')[0];
			const family = font?.getAttribute('face');
			const sizePt = Number(font?.getAttribute('size') ?? 0) / TWIPS_PER_POINT;
			if (family || sizePt > 0)
				control.captionFont = { ...(family && { family }), ...(sizePt > 0 && { sizePt }) };
			const formulas = children(data, 'FmlaMacro', NS.xv);
			for (const formula of formulas)
				control.assignment = combineAssignment(control.assignment, formula.textContent ?? '');
			const saved = savedText(formulas[0]?.textContent ?? '');
			if (formulas.length === 1 && control.assignment === null && saved) control.savedMacro = saved;
			controls.set(id, control);
		}
	} catch (error) {
		if (isWorkbookTooLargeError(error)) throw error;
		// The source drawing stays in the package even when it cannot be displayed.
		pictures.clear();
		return { controls: [], notes, pictures, incomplete: true };
	}
	return {
		controls: Array.from(controls.values()).filter((entry): entry is LegacyControl => !!entry),
		notes,
		pictures,
		incomplete,
	};
}
