// Changes one reviewer made to a passage the other moved. The story alignment meets them at the
// place the passage left; accepting everything must show them where the passage went.
import { cellSourceBlocks } from '../../cell-blocks';
import type { Block, Paragraph, Revision, TextRun } from '../../model';
import { DIRECT_RUN_PROPERTY_KEYS } from '../../run-formatting';
import type { CombineState, CompareContext } from '../context';
import { formatSignature } from '../effective-format';
import { atomicKey, isAtomicRun } from '../tokens';
import { deletionOf, insertionOf, isDeletion, plainRevision, recordedHere } from './revisions';

/** One run on either side of a move, and its first unit counted along that side. */
interface Piece {
	paragraph: Paragraph;
	run: TextRun;
	start: number;
}

interface Move {
	from: Piece[];
	to: Piece[];
}

/** Text typed into the passage, and the unit it stands beside. */
interface Typed {
	paragraph: Paragraph;
	run: TextRun;
	unit: number;
	after: boolean;
}

/** An object is one unit; text is one per UTF-16 unit. */
const unitsOf = (run: TextRun): number => (isAtomicRun(run) ? 1 : run.text.length);

const textOf = (pieces: readonly Piece[]): string =>
	pieces.map(({ run }) => (isAtomicRun(run) ? `\u0000${atomicKey(run)}\u0000` : run.text)).join('');

const fromOriginal = (revision: Revision): boolean =>
	(revision.move?.name ?? revision.id).startsWith('original-');

const moveOf = (revision: Revision | undefined, kind: 'moveFrom' | 'moveTo') =>
	revision?.kind === kind ? revision.move?.name : undefined;

/** A field or a content control stays where it is: its runs belong together. */
const travels = (run: TextRun): boolean =>
	!run.field && !run.fieldInstanceId && !run.contentControl && !run.outerContentControls;

function movesIn(blocks: readonly Block[]): Map<string, Move> {
	const moves = new Map<string, Move>();
	const add = (name: string, side: keyof Move, paragraph: Paragraph, run: TextRun) => {
		const move = moves.get(name) ?? { from: [], to: [] };
		moves.set(name, move);
		const last = move[side].at(-1);
		move[side].push({ paragraph, run, start: last ? last.start + unitsOf(last.run) : 0 });
	};
	const visit = (list: readonly Block[]): void => {
		for (const block of list) {
			if (block.type === 'table') {
				for (const row of block.rows) for (const cell of row) visit(cellSourceBlocks(cell));
				continue;
			}
			for (const run of block.runs) {
				const left = moveOf(run.revision, 'moveFrom');
				if (left !== undefined) add(left, 'from', block, run);
				const arrived = moveOf(insertionOf(run), 'moveTo');
				if (arrived !== undefined) add(arrived, 'to', block, run);
			}
		}
	};
	visit(blocks);
	return moves;
}

/** What the reviewer who did not move the passage typed between two of its units. */
function typedInto(move: Move): Typed[] {
	const typed: Typed[] = [];
	const starts = new Map(move.from.map((piece) => [piece.run, piece.start]));
	const mover = fromOriginal(move.from[0]!.run.revision!);
	for (const paragraph of new Set(move.from.map((piece) => piece.paragraph))) {
		const gone = isDeletion(paragraph.markRevision);
		const isTyped = (run: TextRun) => {
			const insertion = insertionOf(run);
			return Boolean(insertion && !starts.has(run) && fromOriginal(insertion) !== mover);
		};
		let previous: TextRun | undefined;
		for (let index = 0; index < paragraph.runs.length; index++) {
			const run = paragraph.runs[index]!;
			if (!isTyped(run)) {
				if (unitsOf(run)) previous = run;
				continue;
			}
			if (!travels(run)) continue;
			const next = paragraph.runs.slice(index + 1).find((item) => !isTyped(item) && unitsOf(item));
			if (!(previous ? starts.has(previous) : gone) || !(next ? starts.has(next) : gone)) continue;
			if (previous)
				typed.push({
					paragraph,
					run,
					unit: starts.get(previous)! + unitsOf(previous) - 1,
					after: true,
				});
			else if (next) typed.push({ paragraph, run, unit: starts.get(next)!, after: false });
		}
	}
	return typed;
}

/** Keep the destination's links, comments and move. The same change id on the two sides lets
 * a reviewer resolve it once, before or after deciding whether the text should move. */
function applyFormat(run: TextRun, source: TextRun, combine: CombineState): TextRun {
	const change = source.formatRevision!;
	if (run.formatRevision) {
		if (formatSignature(run) === formatSignature(source)) return run;
		combine.conflicts.formatting++;
		if (fromOriginal(change) !== (combine.formatting === 'original')) return run;
	}
	const result: TextRun = { ...run, formatRevision: change };
	for (const key of [
		...DIRECT_RUN_PROPERTY_KEYS,
		'sourceRunPropertiesXml',
		'restoredRunPropertiesXml',
	] as const) {
		if (source[key] === undefined) delete result[key];
		else Object.assign(result, { [key]: source[key] });
	}
	return result;
}

/** Walk both sides once. Either reviewer may have split a word into several runs. */
function formattedArrivals(to: Piece[], formats: Piece[], combine: CombineState) {
	const arrivals = new Map<TextRun, Piece[]>();
	let index = 0;
	let format = formats[index];
	for (const piece of to) {
		const { run, start } = piece;
		const end = start + run.text.length;
		if (!format || format.start >= end) {
			arrivals.set(run, [piece]);
			continue;
		}
		const segments: Piece[] = [];
		let pos = start;
		const add = (until: number, source?: TextRun) => {
			if (until <= pos) return;
			const styled = source ? applyFormat(run, source, combine) : run;
			const text = run.text.slice(pos - start, until - start);
			segments.push({ ...piece, start: pos, run: { ...styled, text } });
			pos = until;
		};
		while (format && format.start < end) {
			const limit = format.start + format.run.text.length;
			add(format.start);
			add(Math.min(end, limit), format.run);
			if (limit > end) break;
			format = formats[++index];
		}
		add(end);
		arrivals.set(run, segments);
	}
	return arrivals;
}

/** One piece of the passage at its new place with the changes that fall in it. */
function rewritten(
	{ run, start }: Piece,
	typed: readonly Typed[],
	deletedAt: (unit: number) => Revision | undefined,
): TextRun[] {
	const result: TextRun[] = [];
	const units = unitsOf(run);
	const arrival = insertionOf(run)!;
	let from = 0;
	const cut = (to: number) => {
		if (to <= from) return;
		const deletion = deletionOf(run) ? undefined : deletedAt(start + from);
		const text = isAtomicRun(run) ? run.text : run.text.slice(from, to);
		result.push(
			deletion
				? {
						...run,
						text,
						revision: plainRevision(deletion, 'delete'),
						insertion: plainRevision(arrival, 'insert'),
					}
				: { ...run, text },
		);
		from = to;
	};
	const own = typed.filter(({ unit }) => unit >= start && unit < start + units);
	for (let offset = 0; offset < units; offset++) {
		if (offset && deletedAt(start + offset) !== deletedAt(start + offset - 1)) cut(offset);
		for (const item of own)
			if (!item.after && item.unit === start + offset) {
				cut(offset);
				result.push(item.run);
			}
		for (const item of own)
			if (item.after && item.unit === start + offset) {
				cut(offset + 1);
				result.push(item.run);
			}
	}
	cut(units);
	return result;
}

/**
 * Takes what one reviewer typed, deleted or formatted to the place the other moved the passage to,
 * in place. A move whose two sides do not hold the same content is left alone, as is a paragraph
 * the result shows whole, and both are counted. A story is given whole (the body, a header, a note
 * or a text box), once its tables are combined. `context.combine.deletedMoves` names the moved runs the other deleted.
 */
export function followMoves(blocks: readonly Block[], context: CompareContext): void {
	const { deletedMoves, conflicts } = context.combine!;
	const moves = [...movesIn(blocks).values()];
	for (const move of moves) {
		const { from, to } = move;
		if (!from.length || !to.length) continue;
		const typed = typedInto(move);
		const deleted = from.filter(({ run }) => deletedMoves.has(run));
		const textChanged = Boolean(typed.length || deleted.length);
		const formats = from.filter(
			({ run }) =>
				run.formatRevision &&
				!recordedHere(run.formatRevision) &&
				fromOriginal(run.formatRevision) !== fromOriginal(run.revision!),
		);
		if (!textChanged && !formats.length) continue;
		if (
			textOf(from) !== textOf(to) ||
			to.some(({ paragraph }) => context.whole.has(paragraph.id)) ||
			from.some(({ paragraph }) => context.whole.has(paragraph.id))
		) {
			// The changes stay where the text was. A move whose whole text the other deleted comes
			// apart and is counted with those (`settleMoves`).
			if (formats.length) conflicts.formatting++;
			if (textChanged && deleted.length < from.length) conflicts.text++;
			continue;
		}
		// Bound the mapping to one continuous, ordinary text passage on each side.
		if (
			formats.length &&
			[from, to].some((side) =>
				side.some(
					({ paragraph, run }) =>
						paragraph !== side[0]!.paragraph || isAtomicRun(run) || !travels(run),
				),
			)
		) {
			conflicts.formatting++;
			formats.length = 0;
			if (!textChanged) continue;
		}
		const byUnit = new Map<number, Revision>();
		for (const { run, start } of deleted) {
			const revision = deletedMoves.get(run)!;
			for (let offset = 0; offset < unitsOf(run); offset++) byUnit.set(start + offset, revision);
			deletedMoves.delete(run);
		}
		const taken = new Set(typed.map(({ run }) => run));
		for (const paragraph of new Set(typed.map((item) => item.paragraph)))
			paragraph.runs = paragraph.runs.filter((run) => !taken.has(run));
		const pieces = formattedArrivals(to, formats, context.combine!);
		for (const paragraph of new Set(to.map((piece) => piece.paragraph)))
			paragraph.runs = paragraph.runs.flatMap((run) => {
				const parts = pieces.get(run);
				if (!parts) return [run];
				return textChanged
					? parts.flatMap((piece) => rewritten(piece, typed, (unit) => byUnit.get(unit)))
					: parts.map((piece) => piece.run);
			});
		if (textChanged) conflicts.text++;
	}
	// The other deletions stay on the place the text left, as the only record of them.
	for (const { from } of moves)
		for (const { run } of from) {
			const deletion = deletedMoves.get(run);
			if (!deletion) continue;
			run.revision = deletion;
			deletedMoves.delete(run);
		}
}
