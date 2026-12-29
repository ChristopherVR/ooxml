import { formatVisioFieldValue, type VisioFieldValue } from './text-fields';
import { fractionalFieldNumber } from './text-field-fraction';

type Dimension = Extract<VisioFieldValue, { kind: 'number' }>['unit'];
/** Display units by their name in U: dimension, size in inches or radians, and Visio's label. */
const UNITS: Record<string, readonly [Dimension, number, string]> = {
	NUM: ['scalar', 1, ''],
	BOOL: ['scalar', 1, ''],
	PER: ['scalar', 0.01, '%'],
	IN: ['length', 1, ' in.'],
	IN_F: ['length', 1, ' in.'],
	MM: ['length', 1 / 25.4, ' mm.'],
	CM: ['length', 1 / 2.54, ' cm.'],
	M: ['length', 1 / 0.0254, ' m'],
	FT: ['length', 12, ' ft.'],
	PT: ['length', 1 / 72, ' pt.'],
	DEG: ['angle', Math.PI / 180, ' deg.'],
	RAD: ['angle', 1, ' rad.'],
	AC: ['scalar', 6_272_640, ' acres'],
};
export const fieldUnit = (name = 'NUM') =>
	Object.hasOwn(UNITS, name.toUpperCase()) ? UNITS[name.toUpperCase()] : undefined;

/** Native FIELDPICTURE numeric formats use the Value cell's display unit. */
export function numericFieldPicture(
	value: VisioFieldValue,
	code: number,
	displayUnit: string | undefined,
): string | undefined {
	if (
		value.kind !== 'number' ||
		code < 0 ||
		code > 18 ||
		(code > 9 && code < 15) ||
		!Number.isInteger(code)
	)
		return undefined;
	const definition = fieldUnit(displayUnit);
	// Page-dependent units, compound feet/inches, dates and locale pictures remain cached.
	if (!definition || definition[0] !== value.unit) return undefined;
	const general = code < 2;
	const decimals = general ? 4 : Math.floor((code - 2) / 2);
	const picture = general ? '0.####' : decimals ? `0.${'0'.repeat(decimals)}` : '0';
	const displayed = value.value / definition[1];
	if (!Number.isFinite(displayed)) return undefined;
	if (code >= 15) {
		const fraction = fractionalFieldNumber(displayed, code < 17 ? 9 : 99);
		return fraction === undefined ? undefined : fraction + (code % 2 === 0 ? definition[2] : '');
	}
	// Integer overflow and larger general-number precision remain unverified.
	if ((general || !decimals) && Math.abs(displayed) > 1e15) return undefined;
	const scientific =
		decimals > 0 &&
		(Math.abs(displayed) >= 1e15 ||
			(displayed !== 0 && Math.abs(displayed) < 0.5 / 10 ** decimals));
	let text: string | undefined;
	if (scientific) {
		const [coefficient, power] = displayed.toExponential().split('e');
		let exponent = Number(power);
		let precision = Math.abs(displayed) >= 1e15 ? decimals : decimals - 1;
		const mantissaPicture = precision ? `0.${'0'.repeat(precision)}` : '0';
		let mantissa = formatVisioFieldValue(
			{ kind: 'number', value: Number(coefficient), unit: 'scalar' },
			mantissaPicture,
		);
		if (mantissa === undefined) return undefined;
		// Native Visio expands the fixed mantissa precision when rounding carries its exponent.
		if (Math.abs(Number(mantissa)) >= 10) {
			exponent += 1;
			precision = decimals;
			mantissa = Math.sign(displayed).toFixed(precision);
		}
		if (general) mantissa = mantissa.replace(/\.?0+$/, '');
		else if (!mantissa.includes('.')) mantissa += '.';
		text = mantissa + (code % 2 ? 'e' : 'E') + exponent;
	} else {
		text = formatVisioFieldValue({ kind: 'number', value: displayed, unit: 'scalar' }, picture);
	}
	return text === undefined ? undefined : text + (code % 2 ? definition[2] : '');
}
