import type { DataValidation } from '../model';
import { readAbsoluteListReference } from './formula';
import { RT } from './ids';
import { Cursor, onGrid } from './records';
import { toRange } from './sheet-props';

const VALIDATION_MESSAGES = [
	['errorTitle', 32],
	['error', 225],
	['promptTitle', 32],
	['prompt', 255],
] as const;

type ValidationMessages = Pick<DataValidation, (typeof VALIDATION_MESSAGES)[number][0]>;

function readValidationMessages(cursor: Cursor): ValidationMessages | undefined {
	const messages: ValidationMessages = {};
	for (const [key, maxLength] of VALIDATION_MESSAGES) {
		if (cursor.remaining < 4) return undefined;
		const length = cursor.u32();
		if (length === 0xffffffff) continue;
		if (length > maxLength || length * 2 > cursor.remaining) return undefined;
		const text = cursor.chars(length);
		if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(text))
			return undefined;
		messages[key] = text;
	}
	return messages;
}

function readListFormula(formula: Cursor): string | undefined {
	const token = formula.u8();
	if (token !== 0x17) return readAbsoluteListReference(formula, token);
	const length = formula.u16();
	if (length * 2 !== formula.remaining) return undefined;
	const list = formula.chars(length);
	return list && !/["\u0000-\u001f\ud800-\udfff\ufffe\uffff]/u.test(list)
		? '"' + list + '"'
		: undefined;
}

// Base BIFF12 BrtDVal list with an inline string or an absolute same-sheet reference.
function readList(cursor: Cursor): DataValidation | undefined {
	if (cursor.remaining < 40) return undefined;
	const flags = cursor.u32();
	const alert = (flags >>> 4) & 7;
	if ((flags & 0xf) !== 3 || (flags & 0x3fc00) !== 0 || alert > 2) return undefined;
	const count = cursor.u32();
	if (!count || count >= 8192 || cursor.remaining < count * 16 + 32) return undefined;
	const ranges: DataValidation['ranges'] = [];
	for (let i = 0; i < count; i++) {
		const range = cursor.rfx();
		if (!onGrid(range)) return undefined;
		ranges.push(toRange(range));
	}
	const messages = readValidationMessages(cursor);
	if (!messages || cursor.remaining < 4) return undefined;
	const size = cursor.u32();
	if (size < 5 || size > 513 || size + 12 !== cursor.remaining) return undefined;
	const formula = new Cursor(cursor.bytes(size), 'BrtDVal.formula1');
	const formula1 = readListFormula(formula);
	if (!formula1 || cursor.u32() || cursor.u32() || cursor.u32()) return undefined;
	return {
		type: 'list',
		ranges,
		formula1,
		showDropDown: (flags & 0x200) === 0,
		...messages,
		...(alert === 1 ? { errorStyle: 'warning' } : alert === 2 ? { errorStyle: 'information' } : {}),
		...(flags & 0x100 ? { allowBlank: true } : {}),
		...(flags & 0x40000 ? { showInputMessage: true } : {}),
		...(flags & 0x80000 ? { showErrorMessage: true } : {}),
	};
}

type UidStep = 'none' | 'begin' | 'uid' | 'end';

/** Publish a collection only once its count, options and all contained records match. */
export class SheetValidations {
	private pending:
		| {
				count: number;
				rules: DataValidation[];
				uid: UidStep;
				unsupported: boolean;
		  }
		| undefined;
	private lost = false;

	constructor(private readonly output: DataValidation[]) {}

	get incomplete(): boolean {
		return this.lost || this.pending !== undefined;
	}

	read(type: number, cursor: Cursor): void {
		const current = this.pending;
		if (type === RT.beginDVals && !current) {
			if (cursor.remaining !== 18) {
				this.lost = true;
				return;
			}
			const promptSettings = cursor.u16();
			cursor.skip(12); // prompt window position and obsolete unused field
			const count = cursor.u32();
			this.pending = {
				count,
				rules: [],
				uid: 'none',
				unsupported: promptSettings !== 0 || count > 65534,
			};
			return;
		}
		if (!current) return;
		if (type === RT.endDVals) {
			if (
				current.unsupported ||
				current.uid !== 'none' ||
				current.rules.length !== current.count ||
				cursor.remaining !== 0
			)
				this.lost = true;
			else for (const rule of current.rules) this.output.push(rule);
			this.pending = undefined;
			return;
		}
		if (current.unsupported) return;
		if (type === RT.frtBegin && current.uid === 'none' && cursor.remaining === 6)
			current.uid = 'begin';
		else if (type === RT.uid && current.uid === 'begin' && cursor.remaining === 16)
			current.uid = 'uid';
		else if (type === RT.frtEnd && current.uid === 'uid' && cursor.remaining === 0)
			current.uid = 'end';
		else if (
			type === RT.dVal &&
			(current.uid === 'none' || current.uid === 'end') &&
			current.rules.length < current.count
		) {
			current.uid = 'none';
			const rule = readList(cursor);
			if (rule) current.rules.push(rule);
			else current.unsupported = true;
		} else current.unsupported = true;
	}
}
