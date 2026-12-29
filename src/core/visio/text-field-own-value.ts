import type { Cell } from './sheet';
import { fractionalFieldNumber } from './text-field-fraction';
import { fieldUnit, numericFieldPicture } from './text-field-numeric';

/** `value` with `least` to `most` decimals. */
function decimals(value: number, least: number, most: number): string {
	// Long pictures show the binary noise of a number, as Visio does; short ones round what is meant.
	const text = (most > 9 ? value : Number(value.toPrecision(14))).toFixed(most);
	const short = most > least ? text.replace(new RegExp(`(\\.\\d{${least}}\\d*?)0+$`), '$1') : text;
	return short.replace(/\.$/, '').replace(/^-(?=[0.]*$)/, '');
}

function feetAndInches(
	value: number,
	inches: (rest: number) => string,
	[feetLabel, inchLabel]: readonly [string, string] = ['', ''],
): string {
	let feet = Math.floor(Math.abs(value) / 12);
	let rest = inches(Math.abs(value) - feet * 12);
	if (Number(rest) === 12) {
		feet++;
		rest = inches(0);
	}
	return `${value < 0 ? '-' : ''}${feet}${feetLabel} ${rest}${inchLabel}`;
}

/**
 * Text of a field whose Value belongs to the shape while its `<fld>` text is still the one of the
 * master. Visio always calculates this text, so the master's is never right (`own-field-value-native.md`).
 * `lengthUnit` is the unit of the page, for lengths in drawing units. Undefined is a date or a
 * picture that is not known here; with `plain` that shows the number, as Visio's own unknown codes do.
 */
export function ownFieldText(
	value: Cell,
	picture: string,
	lengthUnit = 'IN',
	plain = true,
): string | undefined {
	let saved = value.value ?? '';
	let unit = value.unit;
	if (unit === 'DATE' || picture.startsWith('{')) return undefined;
	const code = Number(/^esc\((\d+)\)$/.exec(picture)?.[1] ?? Number.NaN);
	if (unit === 'STR') {
		// A number with or without a unit that is saved as a text is still written as a number.
		const typed = /^(-?\d+(?:[.,]\d+)?) ?(in|mm|cm|m|ft|pt|deg|°|%)?\.?$/.exec(saved);
		const name = typed?.[2] === '%' ? 'PER' : typed?.[2] === '°' ? 'DEG' : typed?.[2];
		if (typed && code > 0 && code < 19 && (name || (code > 1 && code < 10))) {
			unit = name?.toUpperCase();
			saved = String(Number(typed[1]!.replace(',', '.')) * fieldUnit(unit)![1]);
		} else if (picture === '@+') return saved.toUpperCase();
		else if (picture === '@-') return saved.toLowerCase();
		else return code >= 0 || picture.includes('@') ? saved : '';
	}
	if (!picture) return '';
	const [, prefix, whole, least, more, space, labelled] =
		/^(?:<,(%|deg|FEET\/INCH)>)?([#0,]+)(?:\.(0*)(#*))?( *)(u?)$/i.exec(picture) ?? [];
	if (unit === 'DL' || unit === 'DP') unit = lengthUnit;
	if (prefix === '%') unit = 'PER';
	if (prefix === 'deg' || unit === 'DA') unit = 'DEG';
	const internal = Number.parseFloat(saved) || 0;
	const [dimension, size, label] = fieldUnit(unit) ?? (['scalar', 1, ''] as const);
	const number = internal / size;
	if (whole) {
		const from = least?.length ?? 0;
		const to = Math.min(14, from + (more?.length ?? 0));
		if (prefix && prefix.length > 3)
			return feetAndInches(
				Number(internal.toFixed(to)),
				(rest) => decimals(rest, from, to),
				labelled ? [`${space}ft`, `${space}in`] : undefined,
			);
		let text = decimals(number, from, to);
		if (!whole.includes('0')) text = text.replace(/^(-?)0(?=\.)/, '$1');
		if (whole.includes(',')) text = text.replace(/\B(?=(\d{3})+(?!\d))(?<!\.\d*)/g, ',');
		return text + (labelled && label ? space + label.trim() : '');
	}
	if (picture === '@') return decimals(number, 4, 4) + label;
	if (unit === 'F_I' && code < 10) {
		// Feet and inches; a part of no inches is left out.
		const fixed = code > 1 ? (code >> 1) - 1 : undefined;
		return feetAndInches(
			internal,
			(rest) => decimals(rest, fixed ?? 0, fixed ?? 4),
			code % 2 ? [' ft.', ' in.'] : undefined,
		).replace(/ 0(\.0*)?( in\.)?$/, '');
	}
	if (code === 10) return feetAndInches(internal, (rest) => decimals(rest, 0, 3), ["'", '"']);
	if (code === 11) return `${decimals(internal, 0, 4)} rad.`;
	if (code === 12) return `${decimals((internal * 180) / Math.PI, 0, 2)} deg.`;
	if (code === 13 || code === 14)
		return feetAndInches(
			internal,
			(rest) => fractionalFieldNumber(rest, code < 14 ? 9 : 99) ?? '',
			["'", '"'],
		);
	return (
		numericFieldPicture(
			// Rounded, so that a half that is only just missed counts as one.
			{ kind: 'number', value: Number(internal.toPrecision(14)), unit: dimension },
			code,
			fieldUnit(unit) ? unit : undefined,
		) ?? (plain ? decimals(number, 0, 4) : undefined)
	);
}
