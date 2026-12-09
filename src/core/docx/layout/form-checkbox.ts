import { formCheckboxChecked } from '../form-fields';
import type { TextRun } from '../model';
import { DIRECT_RUN_PROPERTY_KEYS } from '../run-formatting';
import type { LayoutObject } from './input';
import { ptToPx } from './units';

/**
 * Word sizes and lays out a legacy check box with the formatting of its field code, not of its
 * begin marker: a begin run left at the 12 pt default before a 10 pt ` FORMCHECKBOX ` takes a
 * 10 pt line, and a 10 pt begin before a 20 pt code a 20 pt one, in every compatibility mode
 * (R-case-cocher-m11/m15). Maps each check box's begin run to a copy carrying its code's direct
 * formatting.
 */
export function checkboxRunsWithCodeFormatting(
	runs: readonly TextRun[],
): Map<TextRun, TextRun> | undefined {
	let result: Map<TextRun, TextRun> | undefined;
	for (let i = 0; i < runs.length; i++) {
		const begin = runs[i]!;
		if (begin.fieldChar !== 'begin' || begin.formField?.kind !== 'checkbox') continue;
		for (let j = i + 1; j < runs.length; j++) {
			const next = runs[j]!;
			if (next.fieldChar) break;
			if (!next.fieldCode?.trim()) continue;
			const merged: TextRun = { ...begin };
			const target = merged as unknown as Record<string, unknown>;
			const source = next as unknown as Record<string, unknown>;
			for (const key of DIRECT_RUN_PROPERTY_KEYS) {
				delete target[key];
				if (source[key] !== undefined) target[key] = source[key];
			}
			(result ??= new Map()).set(begin, merged);
			break;
		}
	}
	return result;
}

/** A legacy form checkbox is a sized inline drawing in Word, independent of the text face. */
export function formCheckboxObject(
	run: TextRun,
	fontSizePt: number,
	useAutoSizeLineMetrics: boolean,
): LayoutObject | undefined {
	const field = run.fieldChar === 'begin' ? run.formField : undefined;
	if (field?.kind !== 'checkbox') return undefined;
	const fixedSize = field.checkBox?.sizeAuto !== true ? field.checkBox?.size : undefined;
	const size = ptToPx(fixedSize ? fixedSize / 2 : fontSizePt);
	const checked = formCheckboxChecked(field);
	const label = checked ? '☒' : '☐';
	const stroke = Math.min(0.25, ptToPx(0.75) / size);
	const paint = ` fill="none" stroke="#000" stroke-width="${stroke}"`;
	return {
		partName: '',
		contentType: '',
		altText: label,
		widthPx: size * 1.14,
		heightPx: size,
		descentPx: size * 0.15,
		formCheckbox: true,
		...(fixedSize
			? { fixedFormCheckboxSize: true }
			: useAutoSizeLineMetrics
				? { autoFormCheckboxUsesBoxFontMetrics: true }
				: {}),
		chart: {
			label,
			shape: true,
			// Each element carries its own paint: the PDF export reads it from the element, not
			// from an enclosing group, and would fill the box black.
			svg:
				`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1.14 1">` +
				`<rect x="0.09" y="${stroke / 2}" width="0.94" height="${1 - stroke}"${paint}/>` +
				(checked ? `<path d="M.23 .16 L.89 .84 M.89 .16 L.23 .84"${paint}/>` : '') +
				'</svg>',
		},
	};
}
