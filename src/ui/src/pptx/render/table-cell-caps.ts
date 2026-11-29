/**
 * Small caps in table cells (`a:rPr/@cap="small"`): the run's text as the nested parts shape text
 * draws (core `cellSmallCapsParts`), in place of its text, and its strikethrough as one line at
 * the run's size (core `strikeLayer`).
 *
 * @module render/table-cell-caps
 */
import type { PartStyle } from 'ooxml-core/pptx/editor/render/small-caps-parts';
import { cellSmallCapsParts, strikeLayer } from 'ooxml-core/pptx/editor/render/small-caps-parts';
import { getSubstituteFontFamily } from 'ooxml-core/pptx';

import type { CellTextRun, TableCellCss } from './table-style';
import { resolveFontAscentPx } from './text-metric-tracking';
import type { ScriptFontPiece } from './text-script-fonts';

/**
 * The strikethrough of a struck Small caps cell run: one line at its full size, or `undefined`
 * when its font's strikeout metrics or size are not known, or it is a superscript or subscript
 * (the parts then draw their own).
 */
export function cellSmallCapsStrike(
	run: CellTextRun,
	cellCss?: TableCellCss,
): PartStyle | undefined {
	if (run.textCaps !== 'small' || !run.strikethrough || run.baseline) {
		return undefined;
	}
	const cellSize = String(cellCss?.fontSize ?? '');
	const pt = run.fontSize ?? (cellSize.endsWith('pt') ? Number.parseFloat(cellSize) : undefined);
	const font = {
		fontFamily: run.fontFamily
			? getSubstituteFontFamily(run.fontFamily)
			: String(cellCss?.fontFamily ?? ''),
		fontSizePx: pt && (pt * 4) / 3,
	};
	return strikeLayer(font, resolveFontAscentPx(font), false);
}

/**
 * The content of a Small caps cell run as nested pieces, drawn inside the run's span in place of
 * its text: each lowercase part as capitals at 0.8 of the run's size, as PowerPoint draws it, with
 * the run's strike on every part when `cellRunStyle` could not draw it once. `undefined` for any
 * other run.
 */
export function cellRunContent(
	run: CellTextRun,
	cellCss?: TableCellCss,
): ScriptFontPiece[] | undefined {
	return run.textCaps === 'small' && run.text
		? cellSmallCapsParts(
				run.text,
				run.baseline,
				run.characterSpacing,
				run.strikethrough === true && !cellSmallCapsStrike(run, cellCss),
			)
		: undefined;
}
