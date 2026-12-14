/**
 * Wire values to runtime values and back, in the Worker. Host objects become proxies (see
 * `proxies.ts`); an object the program made, or a user-defined type, cannot leave the Worker and
 * raises error 445 naming what is not supported. What leaves is bounded like any message.
 */
import {
	EMPTY,
	MISSING,
	NOTHING,
	NULL,
	VT,
	VbaArray,
	VbaRuntimeError,
	notSupported,
	vArr,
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
	vObj,
	vSng,
	vStr,
	type Value,
	type VbaObject,
} from 'vba-interpreter/runtime';
import { VbaProtocolError, WireMeter, type VbaWireObject, type VbaWireValue } from '../run/wire';

/** -2147352572 (DISP_E_PARAMNOTFOUND): the Error value an omitted argument holds. */
const MISSING_CODE = -2147352572;

/** Where wire objects are turned into proxies and proxies back into ids. */
export interface ObjectTable {
	proxy(object: VbaWireObject): VbaObject | null;
	idOf(object: VbaObject): VbaWireObject | undefined;
}

/** A wire value (already checked) as a runtime value. */
export function toValue(wire: VbaWireValue, objects: ObjectTable): Value {
	switch (wire.t) {
		case 'empty':
			return EMPTY;
		case 'null':
			return NULL;
		case 'missing':
			return MISSING;
		case 'boolean':
			return vBool(wire.v);
		case 'byte':
			return vByte(wire.v);
		case 'integer':
			return vInt(wire.v);
		case 'long':
			return vLng(wire.v);
		case 'single':
			return vSng(Math.fround(wire.v));
		case 'double':
			return vDbl(wire.v);
		case 'date':
			return vDate(wire.v);
		case 'currency':
			return vCur(wire.v);
		case 'longlong':
			return vLLng(wire.v);
		case 'decimal':
			return vDec(wire.v, wire.s);
		case 'string': {
			const text = vStr(wire.v);
			if (wire.tailByte === undefined) return text;
			const binary = { ...text, tailByte: wire.tailByte };
			return binary;
		}
		case 'error':
			return wire.v === MISSING_CODE ? MISSING : vErr(wire.v);
		case 'object':
			return wire.id === null ? NOTHING : vObj(objects.proxy(wire));
		case 'array': {
			if (wire.bounds.length === 0) return vArr(new VbaArray(VT.Variant));
			const array = new VbaArray(
				VT.Variant,
				wire.bounds.map(([lo, hi]) => ({ lo, hi })),
			);
			wire.items.forEach((item, index) => {
				array.data[index] = toValue(item, objects);
			});
			return vArr(array);
		}
	}
}

/** A runtime value as a wire value; error 7 when it is larger than a message may carry. */
export function toWire(value: Value, objects: ObjectTable, meter = new WireMeter()): VbaWireValue {
	try {
		return wireOf(value, objects, meter, 0);
	} catch (error) {
		if (error instanceof VbaProtocolError)
			throw new VbaRuntimeError(7, `Out of memory: ${error.message}`);
		throw error;
	}
}

function wireOf(value: Value, objects: ObjectTable, meter: WireMeter, depth: number): VbaWireValue {
	meter.item();
	switch (value.vt) {
		case 0:
			return { t: 'empty' };
		case 1:
			return { t: 'null' };
		case 2:
			return { t: 'integer', v: value.v };
		case 3:
			return { t: 'long', v: value.v };
		case 4:
			return { t: 'single', v: value.v };
		case 5:
			return { t: 'double', v: value.v };
		case 6:
			return { t: 'currency', v: value.v };
		case 7:
			return { t: 'date', v: value.v };
		case 8: {
			meter.chars(value.v.length);
			if ('tailByte' in value && typeof value.tailByte === 'number') {
				meter.chars(1);
				return { t: 'string', v: value.v, tailByte: value.tailByte };
			}
			return { t: 'string', v: value.v };
		}
		case 9: {
			if (value.v === null) return { t: 'object', id: null };
			const wire = objects.idOf(value.v);
			return wire ?? notSupported('Passing an object made by the macro to the application');
		}
		case 10:
			return value.v === MISSING_CODE ? { t: 'missing' } : { t: 'error', v: value.v };
		case 11:
			return { t: 'boolean', v: value.v };
		case 14:
			return { t: 'decimal', v: value.v, s: value.s };
		case 17:
			return { t: 'byte', v: value.v };
		case 20:
			return { t: 'longlong', v: value.v };
		case 36:
			return notSupported('Passing a user-defined type to the application');
		case 8192: {
			if (depth >= meter.budget.maxDepth) throw new VbaProtocolError('Arrays nest too deep.');
			const array = value.v;
			return {
				t: 'array',
				bounds: array.bounds.map(({ lo, hi }) => [lo, hi] as const),
				items: array.data.map((item) => wireOf(item, objects, meter, depth + 1)),
			};
		}
	}
}
