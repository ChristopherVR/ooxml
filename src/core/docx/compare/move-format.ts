import type { Revision, TextRun } from '../model';
import { runPropertiesElement } from '../run-properties-snapshot';
import { buildXml } from '../xml';
import { formatSignature } from './effective-format';
import type { CompareContext } from './context';

/** A run's tracked change turned into one side of a named move (`w:moveFrom`/`w:moveTo`). */
export function moveRevision(
	revision: Revision,
	kind: 'moveFrom' | 'moveTo',
	name: string,
	suffix = '',
): Revision {
	return { ...revision, id: revision.id + suffix, kind, move: { name } };
}

/**
 * The moved-to runs with `w:rPrChange` wherever their direct formatting differs from the same
 * characters of the moved-from runs, as Word records a move whose text was also reformatted.
 * Runs are split at the moved-from run boundaries; texts of different lengths are left as they are.
 */
export function withMoveFormat(
	from: readonly TextRun[],
	to: readonly TextRun[],
	context: CompareContext,
): TextRun[] {
	const text = (runs: readonly TextRun[]) => runs.map((run) => run.text).join('');
	if (!context.compareFormatting || text(from) !== text(to)) return [...to];
	const result: TextRun[] = [];
	let span: { previous: string; revision: Revision } | undefined;
	let fi = 0;
	let fOffset = 0;
	for (const run of to) {
		let offset = 0;
		while (offset < run.text.length) {
			const source = from[fi]!;
			const take = Math.min(run.text.length - offset, source.text.length - fOffset);
			const piece = run.text.slice(offset, offset + take);
			const previous =
				formatSignature(source) === formatSignature(run)
					? undefined
					: buildXml(runPropertiesElement(source));
			if (previous !== undefined && span?.previous !== previous)
				span = { previous, revision: context.revision('formatChange', previous) };
			const formatRevision = previous === undefined ? undefined : span!.revision;
			const last = result.at(-1);
			if (offset > 0 && last && last.formatRevision === formatRevision) last.text += piece;
			else {
				const next: TextRun = { ...run, text: piece };
				delete next.formatRevision;
				if (formatRevision) next.formatRevision = formatRevision;
				result.push(next);
			}
			if (previous === undefined) span = undefined;
			offset += take;
			fOffset += take;
			if (fOffset >= source.text.length) {
				fi++;
				fOffset = 0;
			}
		}
	}
	return result;
}
