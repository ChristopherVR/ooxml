// Changes one reviewer made to a passage the other moved. The story alignment meets them at the
// place the passage left; accepting everything must show them where the passage went.
import { cellSourceBlocks } from '../../cell-blocks';
import type { Block, Paragraph, Revision, TextRun } from '../../model';
import type { CompareContext } from '../context';
import { atomicKey, isAtomicRun } from '../tokens';
import { deletionOf, insertionOf, isDeletion, plainRevision } from './revisions';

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
 * Takes what one reviewer typed into or deleted from a passage to the place the other moved it to,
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
		if (!typed.length && !deleted.length) continue;
		if (
			textOf(from) !== textOf(to) ||
			to.some(({ paragraph }) => context.whole.has(paragraph.id)) ||
			from.some(({ paragraph }) => context.whole.has(paragraph.id))
		) {
			// The changes stay where the text was. A move whose whole text the other deleted comes
			// apart and is counted with those (`settleMoves`).
			if (deleted.length < from.length) conflicts.text++;
			continue;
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
		const pieces = new Map(to.map((piece) => [piece.run, piece]));
		for (const paragraph of new Set(to.map((piece) => piece.paragraph)))
			paragraph.runs = paragraph.runs.flatMap((run) => {
				const piece = pieces.get(run);
				return piece ? rewritten(piece, typed, (unit) => byUnit.get(unit)) : [run];
			});
		conflicts.text++;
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
