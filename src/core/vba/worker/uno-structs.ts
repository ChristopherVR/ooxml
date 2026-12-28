// A small set of inert records from the public UNO IDL reference
// (https://api.libreoffice.org/docs/idl/ref/). These are independent local values.
// The Calc navigation objects on the page remain live, read-only host references.
import {
	EMPTY,
	VbaRuntimeError,
	hostClass,
	toBigInt,
	toBool,
	toInt,
	toLng,
	toStr,
	vBool,
	vDbl,
	vInt,
	vLng,
	vObj,
	vStr,
	type MemberDef,
	type Value,
	type VbaObject,
} from 'vba-interpreter/runtime';

type Field = 'string' | 'short' | 'long' | 'ushort' | 'ulong' | 'boolean' | 'state' | 'any';
type Schema = Readonly<Record<string, Field>>;
const date = { Day: 'ushort', Month: 'ushort', Year: 'short' } as const;
const time = {
	NanoSeconds: 'ulong',
	Seconds: 'ushort',
	Minutes: 'ushort',
	Hours: 'ushort',
	IsUTC: 'boolean',
} as const;
const point = { X: 'long', Y: 'long' } as const;
const size = { Width: 'long', Height: 'long' } as const;
const schemas: Readonly<Record<string, Schema>> = {
	'beans.PropertyValue': { Name: 'string', Handle: 'long', Value: 'any', State: 'state' },
	'beans.NamedValue': { Name: 'string', Value: 'any' },
	'table.CellAddress': { Sheet: 'short', Column: 'long', Row: 'long' },
	'table.CellRangeAddress': {
		Sheet: 'short',
		StartColumn: 'long',
		StartRow: 'long',
		EndColumn: 'long',
		EndRow: 'long',
	},
	'awt.Point': point,
	'awt.Size': size,
	'awt.Rectangle': { ...point, ...size },
	'util.Date': date,
	'util.Time': time,
	'util.DateTime': { ...time, ...date },
};

const MAX_RECORDS = 1024;
const MAX_TEXT = 16_384;
const MAX_TOTAL_TEXT = 1_048_576;

function convert(type: Field, value: Value): Value {
	// Restrict Any to scalar data. Records never retain proxies, code objects or containers.
	if (value.vt === 9 || value.vt === 36 || value.vt === 8192 || value.vt === 10)
		throw new VbaRuntimeError(13);
	if (value.vt === 8 && value.v.length > MAX_TEXT) throw new VbaRuntimeError(14);
	switch (type) {
		case 'any':
			return value;
		case 'string':
			return vStr(toStr(value));
		case 'boolean':
			return vBool(toBool(value));
		case 'short':
			return vInt(toInt(value));
		case 'long':
			return vLng(toLng(value));
		case 'ushort':
			return vLng(Number(toBigInt(value, 0n, 65535n)));
		case 'ulong': {
			const n = Number(toBigInt(value, 0n, 4294967295n));
			return n <= 2147483647 ? vLng(n) : vDbl(n);
		}
		case 'state': {
			// PropertyState: DIRECT_VALUE, DEFAULT_VALUE, AMBIGUOUS_VALUE.
			const n = toLng(value);
			if (n < 0 || n > 2) throw new VbaRuntimeError(5);
			return vLng(n);
		}
	}
}

interface RecordState {
	readonly values: Map<string, Value>;
	readonly budget: UnoStructs;
}

function member(field: string, type: Field): MemberDef<RecordState> {
	const initial = convert(type, EMPTY);
	return {
		get: ({ values }, args) => {
			if (args.length) throw new VbaRuntimeError(450);
			return values.get(field) ?? initial;
		},
		let: ({ values, budget }, args, value) => {
			if (args.length) throw new VbaRuntimeError(450);
			const stored = convert(type, value);
			if (stored.vt === 8) budget.charge(stored.v.length);
			values.set(field, stored);
		},
	};
}

const types = Object.entries(schemas).map(([type, fields]) => {
	const name = 'com.sun.star.' + type;
	const members = Object.fromEntries(
		Object.entries(fields).map(([field, kind]) => [field, member(field, kind)]),
	);
	return { name, create: hostClass<RecordState>({ name, members }) };
});

const constructor = hostClass<UnoStructs>({
	name: 'CreateUnoStruct',
	defaultMember: 'Item',
	members: {
		Item: {
			params: ['UnoTypeName'],
			required: 1,
			get: (records, [name]) => {
				if (name?.vt !== 8) throw new VbaRuntimeError(13);
				return vObj(records.create(name.v));
			},
		},
	},
});

/** A worker-local budget shared by New, auto-instantiated elements and CreateUnoStruct. */
export class UnoStructs {
	#count = 0;
	#chars = 0;
	readonly #factories = new Map(types.map(({ name, create }) => [name.toLowerCase(), create]));
	readonly dataStructs = Object.fromEntries(
		types.map(({ name }) => [name, () => this.create(name)]),
	);
	readonly createUnoStruct = constructor(this);

	begin(): void {
		this.#count = 0;
		this.#chars = 0;
	}

	charge(chars: number): void {
		this.#chars += chars;
		if (this.#chars > MAX_TOTAL_TEXT) throw new VbaRuntimeError(14);
	}

	create(name: string): VbaObject {
		const make = name.length <= 255 && this.#factories.get(name.toLowerCase());
		if (!make) throw new VbaRuntimeError(429, 'Unsupported data structure');
		if (++this.#count > MAX_RECORDS) throw new VbaRuntimeError(7);
		return make({ values: new Map(), budget: this });
	}
}
