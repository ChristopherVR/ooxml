// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { hexToRgbChannels, toHex } from '../color/index';

/*
 * Word's rule for `w:themeTint`, `w:themeShade`, `w:themeFillTint` and `w:themeFillShade`.
 *
 * MS-OI29500 2.1.72 (17.3.2.6) describes the transform as HSL luminance: shade is L * s and tint
 * is L * t + (1 - t). Word evaluates it in integer HLS arithmetic on a 0-1530 scale (six hue
 * sectors of 255 steps), truncating every division. Fitted to, and exact for, 92,160 colours Word
 * 16 cached when it saved documents carrying every tint and shade byte over 168 theme colours
 * (text, paragraph and run shading, borders and underlines), and for both worked examples in
 * MS-OI29500. Floating-point HSL differs from that corpus by one channel level in over a third of
 * the chromatic cases.
 */
const SCALE = 1530;

/** Byte form of a tint/shade fraction (`0x99` is 0.6), as Word stores it. */
function themeByte(fraction: number): number {
	return Math.round(Math.min(1, Math.max(0, fraction)) * 255);
}

/**
 * Applies Word's theme tint (`toward` 'white') or shade ('black') with the given byte
 * (0-255; 255 leaves the colour unchanged) to `#RRGGBB`, returning upper-case `#RRGGBB`.
 */
export function applyWordThemeTransform(
	hex: string,
	toward: 'white' | 'black',
	byte: number,
): string {
	const rgb = /^#?[0-9a-fA-F]{6}$/.test(hex) ? hexToRgbChannels(hex) : null;
	if (!rgb) return hex;
	const channels = [rgb.r, rgb.g, rgb.b];
	const out = byte >= 255 ? channels : transform(channels, toward, Math.max(0, Math.round(byte)));
	return `#${out.map((value) => toHex(value)).join('')}`.toUpperCase();
}

function transform(channels: number[], toward: 'white' | 'black', byte: number): number[] {
	const max = Math.max(...channels);
	const min = Math.min(...channels);
	const sum = max + min;
	const lum = 3 * sum; // (max + min) / 510 on the 1530 scale
	const lum2 =
		toward === 'black'
			? Math.floor((lum * byte) / 255)
			: Math.floor((lum * byte + SCALE * (255 - byte)) / 255);
	if (max === min) {
		const grey = Math.floor((lum2 * 255) / SCALE);
		return [grey, grey, grey];
	}
	const delta = max - min;
	const sat = Math.floor((delta * SCALE) / (sum <= 255 ? sum : 510 - sum));
	const high =
		2 * lum2 <= SCALE
			? Math.floor((lum2 * (SCALE + sat)) / SCALE)
			: lum2 + sat - Math.floor((lum2 * sat) / SCALE);
	const low = Math.max(0, 2 * lum2 - high);
	const toByte = (value: number) => Math.min(255, Math.floor((value * 255) / SCALE));
	return channels.map((channel) => {
		if (channel === max) return toByte(high);
		if (channel === min) return toByte(low);
		const mix = Math.floor(((channel - min) * 255) / delta);
		return toByte(low + Math.floor(((high - low) * mix) / 255));
	});
}

/** Word's `themeTint` toward white; `fraction` 0 = white, 1 = unchanged. */
export function applyWordThemeTint(hex: string, fraction: number): string {
	return applyWordThemeTransform(hex, 'white', themeByte(fraction));
}

/** Word's `themeShade` toward black; `fraction` 0 = black, 1 = unchanged. */
export function applyWordThemeShade(hex: string, fraction: number): string {
	return applyWordThemeTransform(hex, 'black', themeByte(fraction));
}
