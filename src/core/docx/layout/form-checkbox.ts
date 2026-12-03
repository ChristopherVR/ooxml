import { formCheckboxChecked } from '../form-fields';
import type { TextRun } from '../model';
import type { LayoutObject } from './input';
import { ptToPx } from './units';

/** A legacy form checkbox is a sized inline drawing in Word, independent of the text face. */
export function formCheckboxObject(run: TextRun, fontSizePt: number): LayoutObject | undefined {
	const field = run.fieldChar === 'begin' ? run.formField : undefined;
	if (field?.kind !== 'checkbox') return undefined;
	const fixedSize = field.checkBox?.sizeAuto !== true ? field.checkBox?.size : undefined;
	const size = ptToPx(fixedSize ? fixedSize / 2 : fontSizePt);
	const checked = formCheckboxChecked(field);
	const label = checked ? '☒' : '☐';
	const stroke = Math.min(0.25, ptToPx(0.75) / size);
	return {
		partName: '',
		contentType: '',
		altText: label,
		widthPx: size * 1.14,
		heightPx: size,
		descentPx: size * 0.15,
		formCheckbox: true,
		chart: {
			label,
			shape: true,
			svg:
				`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1.14 1"><g fill="none" stroke="#000" stroke-width="${stroke}">` +
				`<rect x="0.09" y="${stroke / 2}" width="0.94" height="${1 - stroke}"/>` +
				(checked ? '<path d="M.23 .16 L.89 .84 M.89 .16 L.23 .84"/>' : '') +
				'</g></svg>',
		},
	};
}
