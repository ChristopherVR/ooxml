/** Scalars between a paused frame's snapshot and the values an expression is evaluated with. */
import {
	EMPTY,
	NULL,
	vBool,
	vByte,
	vCur,
	vDate,
	vDbl,
	vDec,
	vErr,
	vInt,
	vLLng,
	vLng,
	vSng,
	vStr,
	type Value,
} from 'vba-interpreter/runtime';
import type { VbaDebugLocal, VbaDebugValue } from '../run/debug';

const MAX_TEXT = 256;

/** A snapshot's scalar as the value the variable holds. */
export function valueOf({ vt, value, tailByte }: VbaDebugLocal): Value {
	const exact = () => BigInt(String(value).replace('.', ''));
	switch (vt) {
		case 1:
			return NULL;
		case 2:
			return vInt(Number(value));
		case 3:
			return vLng(Number(value));
		case 4:
			return vSng(Number(value));
		case 5:
			return vDbl(Number(value));
		case 6:
			return vCur(exact());
		case 7:
			return vDate(Number(value));
		case 8: {
			const text = vStr(String(value));
			return tailByte === undefined ? text : { ...text, tailByte };
		}
		case 10:
			return vErr(Number(value));
		case 11:
			return vBool(value === true);
		case 14:
			return vDec(exact(), String(value).split('.')[1]?.length ?? 0);
		case 17:
			return vByte(Number(value));
		case 20:
			return vLLng(exact());
		default:
			return EMPTY;
	}
}

function decimal(value: bigint, scale: number): string {
	const digits = (value < 0n ? -value : value).toString().padStart(scale + 1, '0');
	const at = digits.length - scale;
	return `${value < 0n ? '-' : ''}${digits.slice(0, at)}${scale ? `.${digits.slice(at)}` : ''}`;
}

/** A result as the snapshot writes a local; undefined for anything but a scalar. */
export function describe(value: Value): VbaDebugValue | undefined {
	const { vt } = value;
	switch (value.vt) {
		case 0:
		case 1:
			return { vt, value: null };
		case 2:
		case 3:
		case 4:
		case 5:
		case 7:
		case 10:
		case 11:
		case 17:
			return { vt, value: value.v };
		case 6:
			return { vt, value: decimal(value.v, 4) };
		case 14:
			return { vt, value: decimal(value.v, value.s) };
		case 20:
			return { vt, value: decimal(value.v, 0) };
		case 8:
			if (value.v.length > MAX_TEXT)
				return { vt, value: value.v.slice(0, MAX_TEXT), truncated: true };
			return {
				vt,
				value: value.v,
				...('tailByte' in value &&
					typeof value.tailByte === 'number' && { tailByte: value.tailByte }),
			};
		default:
			return;
	}
}
