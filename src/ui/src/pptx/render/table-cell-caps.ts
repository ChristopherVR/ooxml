/**
 * Small caps in table cells (`a:rPr/@cap="small"`): the run's text as the nested parts shape text
 * draws (core `cellSmallCapsParts`), in place of its text.
 *
 * @module render/table-cell-caps
 */
import { cellSmallCapsParts } from 'ooxml-core/pptx/editor/render/small-caps-parts';

import type { CellTextRun } from './table-style';
import type { ScriptFontPiece } from './text-script-fonts';

/**
 * The content of a Small caps cell run as nested pieces, drawn inside the run's span in place of
 * its text: each lowercase part as capitals at 0.8 of the run's size, as PowerPoint draws it, with
 * the run's strike on every part (`cellRunStyle` takes it off the run). `undefined` for any other
 * run.
 */
export const cellRunContent = (
	run: CellTextRun,
	_cellCss?: unknown,
): ScriptFontPiece[] | undefined =>
	run.textCaps === 'small' && run.text
		? cellSmallCapsParts(run.text, run.baseline, run.characterSpacing, run.strikethrough === true)
		: undefined;
