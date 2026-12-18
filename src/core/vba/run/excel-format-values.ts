import { rgbToUpperHex } from '../../color/hex-rgb';
import type { Color } from '../../xlsx/model';
import { VbaHostError } from './host-objects';
import { officeNumeric } from './office';
import type { VbaWireValue } from './wire';

/** A number the way Excel converts a property value: numeric text counts, other text is error 1004. */
export function numeric(value: VbaWireValue): number {
	if (value.t === 'string') {
		const text = value.v.trim();
		if (text.length > 64 || !/^[+0-9.eE-]+$/.test(text) || !Number.isFinite(Number(text)))
			throw new VbaHostError(1004);
		return Number(text);
	}
	if (value.t === 'currency') return Number(value.v) / 10000;
	if (value.t === 'longlong') return Number(value.v);
	if (value.t === 'decimal') return Number(value.v) / 10 ** value.s;
	return officeNumeric(value);
}

/** An RGB `Color` value (red in the lowest byte); -1 is the automatic font color. */
export function color(value: VbaWireValue, font: boolean): Color {
	const number = numeric(value);
	const low = Math.floor(number);
	// Color is converted to a Long, including ties to even.
	const n = number - low === 0.5 && low % 2 === 0 ? low : Math.round(number);
	if (n < -2147483648 || n > 2147483647) throw new VbaHostError(1004);
	if (font && n === -1) return { auto: true };
	// Excel packs RGB with red in the least significant byte.
	return { rgb: 'FF' + rgbToUpperHex([n & 255, (n >>> 8) & 255, (n >>> 16) & 255]).slice(1) };
}

/** A theme or indexed color differs from an explicit RGB value even if both display the same. */
export function colorKey(source: Color | undefined): string {
	if (source?.rgb !== undefined)
		return 'rgb:' + source.rgb.slice(-6).toUpperCase() + ':' + (source.tint ?? 0);
	if (source?.theme !== undefined) return 'theme:' + source.theme + ':' + (source.tint ?? 0);
	if (source?.indexed !== undefined) return 'index:' + source.indexed + ':' + (source.tint ?? 0);
	return 'auto';
}
