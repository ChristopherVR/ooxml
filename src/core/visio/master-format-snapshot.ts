import { fail } from './package-common';

/**
 * What Edit Master changes on a master's shape: its default size (geometry), its fill and line
 * and the formatting of its text, besides its default text. Colours are `#rrggbb`, sizes inches,
 * the line weight and font size points.
 */
export interface VisioMasterFormat {
	text?: string;
	width?: number;
	height?: number;
	fillColor?: string;
	lineColor?: string;
	lineWeight?: number;
	fontColor?: string;
	fontSize?: number;
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	horizontalAlign?: 'left' | 'center' | 'right' | 'justify';
}

const COLOR = /^#[0-9a-f]{6}$/i;
export const MASTER_TEXT_ALIGNMENTS = ['left', 'center', 'right', 'justify'] as const;

/** Copy and validate a master format; nothing is changed when every field is left out. */
export function snapshotVisioMasterFormat(input: VisioMasterFormat): VisioMasterFormat {
	if (typeof input !== 'object' || input === null) fail('INVALID_EDIT', 'Invalid master format.');
	const result: VisioMasterFormat = {};
	const size = (value: unknown, what: string, min: number, max: number) => {
		if (typeof value !== 'number' || !Number.isFinite(value) || value < min || value > max)
			fail('INVALID_EDIT', `${what} must be between ${min} and ${max}.`);
		return value as number;
	};
	const color = (value: unknown) => {
		if (typeof value !== 'string' || !COLOR.test(value))
			fail('INVALID_EDIT', 'Colours must be #rrggbb.');
		return (value as string).toLowerCase();
	};
	if (input.text !== undefined) {
		if (
			typeof input.text !== 'string' ||
			input.text.length > 4096 ||
			/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/u.test(input.text)
		)
			fail('UNSUPPORTED_TEXT_EDIT', 'Enter plain text of up to 4096 characters.');
		result.text = input.text.replace(/\r\n?/g, '\n');
	}
	if (input.width !== undefined) result.width = size(input.width, 'Width', 0.01, 1000);
	if (input.height !== undefined) result.height = size(input.height, 'Height', 0.01, 1000);
	if (input.fillColor !== undefined) result.fillColor = color(input.fillColor);
	if (input.lineColor !== undefined) result.lineColor = color(input.lineColor);
	if (input.lineWeight !== undefined)
		result.lineWeight = size(input.lineWeight, 'Line weight', 0, 72);
	if (input.fontColor !== undefined) result.fontColor = color(input.fontColor);
	if (input.fontSize !== undefined) result.fontSize = size(input.fontSize, 'Font size', 1, 1638);
	for (const key of ['bold', 'italic', 'underline'] as const)
		if (input[key] !== undefined) {
			if (typeof input[key] !== 'boolean') fail('INVALID_EDIT', `${key} must be true or false.`);
			result[key] = input[key];
		}
	if (input.horizontalAlign !== undefined) {
		if (!MASTER_TEXT_ALIGNMENTS.includes(input.horizontalAlign))
			fail('INVALID_EDIT', 'Alignment must be left, center, right or justify.');
		result.horizontalAlign = input.horizontalAlign;
	}
	return result;
}
