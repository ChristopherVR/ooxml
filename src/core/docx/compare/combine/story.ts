// Word's Review > Combine: one story of two reviewed copies as one story with both copies'
// tracked changes. The text both copies started from is aligned first, so a deletion marked in
// either copy lands on the text it was made on and an insertion lands where its reviewer put it.
import type { Block, Paragraph, Revision, TextRun } from '../../model';
import { PARAGRAPH_FORMAT_KEYS } from '../../restore-paragraph-format';
import { runPropertiesElement } from '../../run-properties-snapshot';
import { buildXml } from '../../xml';
import type { ChangeKind, CompareContext } from '../context';
import { diffKeys } from '../diff';
import { formatSignature } from '../effective-format';
import { compareTables, deletedTable, insertedTable } from '../table';
import {
	deletionOf,
	formatChangeOf,
	insertionOf,
	isDeletion,
	markInsertionOf,
	originOf,
	plainRevision,
} from './revisions';
import { matchEntries } from './gap';
import {
	entriesOf,
	joinSides,
	matchUnits,
	segmentsOf,
	takeLead,
	type Entry,
	type Side,
} from './sides';
import { carriedTable } from './table';

type Marks<K extends string> = { [key in K]?: Revision | undefined };
type RunMarks = Marks<'revision' | 'insertion' | 'formatRevision'> & {
	/** The other copy's deletion of text `revision` moves away. */
	deletedToo?: Revision | undefined;
};
type ParagraphMarks = Marks<'markRevision' | 'markInsertion' | 'formatRevision'>;
/** The change recorded for content its copy shows without tracking; none keeps it as it is. */
type OwnKind = 'insert' | 'delete' | undefined;

/** Run fields that belong to the place in the revised document, whichever copy's formatting wins. */
const PLACE_KEYS = [
	'link',
	'field',
	'fieldInstanceId',
	'fieldFlags',
	'contentControl',
	'outerContentControls',
	'bidiControls',
	'commentIds',
] as const satisfies readonly (keyof TextRun)[];

const present = <K extends string>(marks: Marks<K>) =>
	Object.fromEntries(Object.entries(marks).filter(([, value]) => value)) as {
		[key in K]?: Revision;
	};

const formatKey = (paragraph: Paragraph) =>
	JSON.stringify(PARAGRAPH_FORMAT_KEYS.map((key) => paragraph[key] ?? null));

class CombinedStory {
	readonly blocks: Block[] = [];
	private runs: TextRun[] = [];
	private last: { source: TextRun; marks: RunMarks; comments: string } | undefined;
	private span: { kind: ChangeKind; previous: string | undefined; revision: Revision } | undefined;
	private readonly imported = new Map<TextRun, TextRun | undefined>();
	/** The runs whose deletion a paragraph shown inserted whole could not take. */
	private readonly refused = new Set<TextRun>();
	private merged: { a: TextRun; b: TextRun; source: TextRun; marks: RunMarks } | undefined;

	constructor(private readonly context: CompareContext) {}

	/** A revision by the combination's own author, one per contiguous span. */
	private own(kind: ChangeKind, previous?: string): Revision {
		if (this.span?.kind !== kind || this.span.previous !== previous)
			this.span = { kind, previous, revision: this.context.revision(kind, previous) };
		return this.span.revision;
	}

	private push(source: TextRun, text: string, marks: RunMarks, original?: TextRun): void {
		const revision = this.span?.revision;
		if (revision !== marks.revision && revision !== marks.insertion) this.span = undefined;
		const added = this.context.importComments(original?.commentIds);
		const comments = added.length
			? [...new Set([...(source.commentIds ?? []), ...added])]
			: source.commentIds;
		const key = (comments ?? []).join(' ');
		const last = this.last;
		if (
			last?.source === source &&
			text &&
			last.comments === key &&
			last.marks.revision === marks.revision &&
			last.marks.insertion === marks.insertion &&
			last.marks.formatRevision === marks.formatRevision &&
			last.marks.deletedToo === marks.deletedToo
		) {
			this.runs.at(-1)!.text += text;
			return;
		}
		const run: TextRun = { ...source, text };
		delete run.revision;
		delete run.insertion;
		delete run.formatRevision;
		const { deletedToo, ...tracked } = marks;
		const shown = { ...run, ...present(tracked), ...(comments && { commentIds: comments }) };
		this.runs.push(shown);
		if (deletedToo) this.context.combine!.deletedMoves.set(shown, deletedToo);
		this.last = { source, marks, comments: key };
	}

	private close(paragraph: Paragraph, marks: ParagraphMarks): void {
		const result: Paragraph = { ...paragraph, runs: this.runs };
		delete result.markRevision;
		delete result.markInsertion;
		delete result.formatRevision;
		this.blocks.push({ ...result, ...present(marks) });
		this.runs = [];
		this.last = undefined;
		this.span = undefined;
	}

	private importRun(run: TextRun): TextRun | undefined {
		if (!this.imported.has(run)) this.imported.set(run, this.context.importRun(run));
		return this.imported.get(run);
	}

	/** The tracked changes of a run only one copy has, with `own` recorded where it has none. */
	private runMarks(run: TextRun, own: OwnKind, whole = false): RunMarks {
		const deletion = deletionOf(run);
		const format = formatChangeOf(run);
		if (insertionOf(run) || !own)
			return {
				revision: run.revision,
				insertion: run.insertion,
				formatRevision: run.formatRevision,
			};
		// A paragraph shown inserted whole goes as a whole when its insertion is rejected.
		if (deletion)
			return {
				revision: deletion,
				insertion: whole ? this.own('insert') : undefined,
				formatRevision: format,
			};
		return { revision: this.own(own), formatRevision: format };
	}

	private paragraphMarks(paragraph: Paragraph, own: OwnKind, whole = false): ParagraphMarks {
		const { markRevision, markInsertion, formatRevision } = paragraph;
		if (markInsertionOf(paragraph) || !own) return { markRevision, markInsertion, formatRevision };
		if (isDeletion(markRevision))
			return {
				markRevision,
				markInsertion: whole ? this.context.revision('insert') : undefined,
				formatRevision,
			};
		return { markRevision: this.context.revision(own), formatRevision };
	}

	/** Content only the original has. */
	original(entry: Entry, own: OwnKind): void {
		const { item, text } = entry;
		if (item.kind === 'table') {
			const blocks = own
				? deletedTable(item.table, this.context)
				: carriedTable(item.table, this.context);
			this.blocks.push(...blocks);
			return;
		}
		if (item.kind === 'mark') {
			const source = item.paragraph;
			const paragraph = { ...this.context.importParagraph(source), id: this.context.blockId() };
			this.context.deletedParagraphs.set(paragraph.id, source);
			this.close(paragraph, this.paragraphMarks(source, own));
			return;
		}
		const run = this.importRun(item.run);
		if (entry.state === 'point') {
			// An empty run marks a comment's place or nothing the result needs from the original.
			if (run?.commentIds?.length) this.push(run, '', {});
			return;
		}
		if (run) this.push(run, text, this.runMarks(item.run, own));
	}

	/** Content only the revised document has, or shows whole with the comments of the original. */
	revised(entry: Entry, own: OwnKind, original?: TextRun): void {
		const { item, text } = entry;
		if (item.kind === 'table')
			this.blocks.push(...(own ? insertedTable(item.table, this.context) : [item.table]));
		else if (item.kind === 'mark')
			this.close(item.paragraph, this.paragraphMarks(item.paragraph, own, item.whole));
		else this.push(item.run, text, this.runMarks(item.run, own, item.whole), original);
	}

	/**
	 * Text both copies have: the insertion either still tracks, either copy's deletion of it, and
	 * the formatting of one of them.
	 */
	private mergeRun(a: TextRun, b: TextRun): { source: TextRun; marks: RunMarks } {
		if (this.merged?.a === a && this.merged.b === b) return this.merged;
		const [left, right] = [deletionOf(a), deletionOf(b)];
		const insertion = insertionOf(b) ?? insertionOf(a);
		// Text one reviewer moved and the other deleted keeps the move; `followMoves` takes the
		// deletion to where the text went.
		const deletion =
			left?.kind === 'moveFrom' && right?.kind === 'delete' && !insertion ? left : (right ?? left);
		const other = deletion === left ? right : left;
		const deletedToo =
			!insertion && deletion?.kind === 'moveFrom' && other?.kind === 'delete' ? other : undefined;
		if (
			left?.kind === 'moveFrom' &&
			right?.kind === 'moveFrom' &&
			!insertion &&
			left.move &&
			right.move &&
			originOf(left) !== originOf(right)
		)
			this.context.combine!.overlappingMoves.set(
				`${left.move.name}\u0000${right.move.name}`,
				left.move.name,
			);
		const [from, to] = [formatChangeOf(a), formatChangeOf(b)];
		const differs = formatSignature(a) !== formatSignature(b);
		let source = b;
		let format = to ?? (differs ? undefined : from);
		if (differs && from && to) this.context.combine!.conflicts.formatting++;
		if (differs && from && (!to || this.context.combine!.formatting === 'original')) {
			const taken = this.importRun(a);
			if (taken) {
				const run: Record<string, unknown> = { ...taken };
				for (const key of PLACE_KEYS)
					if (b[key] === undefined) delete run[key];
					else run[key] = b[key];
				source = run as unknown as TextRun;
				format = from;
			}
		} else if (differs && !from && !to && this.context.compareFormatting)
			format = this.own('formatChange', buildXml(runPropertiesElement(a)));
		this.merged = {
			a,
			b,
			source,
			marks: deletion
				? {
						// Text inserted and then deleted is saved as just that, not as sides of a move.
						revision: insertion ? plainRevision(deletion, 'delete') : deletion,
						insertion: insertion && plainRevision(insertion, 'insert'),
						formatRevision: format,
						deletedToo,
					}
				: insertion
					? { revision: insertion, formatRevision: format }
					: { revision: format },
		};
		return this.merged;
	}

	private mergeMark(a: Paragraph, b: Paragraph, insertion?: Revision): void {
		this.context.pairedMarks.set(a.id, b.id);
		const deletion = isDeletion(b.markRevision)
			? b.markRevision
			: isDeletion(a.markRevision)
				? a.markRevision
				: undefined;
		const mark: ParagraphMarks = deletion
			? {
					markRevision: insertion ? plainRevision(deletion, 'delete') : deletion,
					markInsertion: insertion && plainRevision(insertion, 'insert'),
				}
			: { markRevision: insertion };
		const { combine } = this.context;
		const differs = formatKey(a) !== formatKey(b);
		if (differs && a.formatRevision && b.formatRevision) combine!.conflicts.formatting++;
		if (
			a.formatRevision &&
			(!b.formatRevision || (differs && combine!.formatting === 'original'))
		) {
			const source = this.context.importParagraph(a);
			if ((a.style && !source.style) || (a.numbering && !source.numbering))
				this.context.omitted.add('paragraphFormatting');
			const paragraph: Record<string, unknown> = { ...b };
			for (const key of PARAGRAPH_FORMAT_KEYS)
				if (key === 'dropCap') continue;
				else if (source[key] === undefined) delete paragraph[key];
				else paragraph[key] = source[key];
			this.close(paragraph as unknown as Paragraph, {
				...mark,
				formatRevision: a.formatRevision,
			});
			return;
		}
		const formatRevision = b.formatRevision ?? this.context.paragraphFormat(a, b);
		this.close(b, { ...mark, formatRevision });
	}

	private pair(a: Side, ai: number, b: Side, bi: number): void {
		const left = a.items[ai]!;
		const right = b.items[bi]!;
		if (left.kind === 'table' && right.kind === 'table')
			this.blocks.push(...compareTables(left.table, right.table, this.context, false));
		else if (left.kind === 'mark' && right.kind === 'mark')
			this.mergeMark(left.paragraph, right.paragraph);
		else if (left.kind === 'run' && right.kind === 'run') {
			const { source, marks } = this.mergeRun(left.run, right.run);
			this.push(source, b.chars[bi]!, marks, left.run);
		}
	}

	/** The same content between two shared units in both copies, each copy's changes to it kept. */
	private merge(a: Entry, b: Entry): void {
		const [left, right] = [a.item, b.item];
		if (left.kind === 'table' && right.kind === 'table')
			this.blocks.push(...compareTables(left.table, right.table, this.context, false));
		else if (left.kind === 'mark' && right.kind === 'mark') {
			const [from, to] = [left.paragraph, right.paragraph];
			if (right.whole) {
				this.context.pairedMarks.set(from.id, to.id);
				this.revised(b, undefined);
			} else this.mergeMark(from, to, markInsertionOf(to) ?? markInsertionOf(from));
		} else if (left.kind === 'run' && right.kind === 'run') {
			if (b.state === 'point' || right.whole) {
				// A paragraph shown whole keeps its runs as they are: the other deletion is reported.
				const { run } = left;
				if (deletionOf(run) && !deletionOf(right.run) && !this.refused.has(run)) {
					this.refused.add(run);
					this.context.combine!.conflicts.text++;
				}
				this.revised(b, undefined, run);
				return;
			}
			const { source, marks } = this.mergeRun(left.run, right.run);
			this.push(source, b.text, marks, left.run);
		}
	}

	/** Content between two shared units: what each copy has there on its own, the original's first. */
	private between(a: Entry[], b: Entry[]): void {
		let i = 0;
		let j = 0;
		const alone = (untilA: number, untilB: number) => {
			const [mine, theirs] = [a.slice(i, untilA), b.slice(j, untilB)];
			for (const entry of mine)
				this.original(entry, entry.state === 'extra' ? 'delete' : undefined);
			for (const entry of theirs)
				this.revised(entry, entry.state === 'extra' ? 'insert' : undefined);
			if ([mine, theirs].every((side) => side.some((entry) => entry.state === 'inserted')))
				this.context.combine!.conflicts.text++;
		};
		for (const [ai, bi] of matchEntries(a, b, this.context.granularity)) {
			alone(ai, bi);
			this.merge(a[ai]!, b[bi]!);
			i = ai + 1;
			j = bi + 1;
		}
		alone(a.length, b.length);
	}

	/** Writes two aligned stretches; `pairs` are their shared units in order. */
	emit(a: Side, b: Side, pairs: Iterable<readonly [number, number]>): void {
		let i = 0;
		let j = 0;
		const region = (ai: number, bi: number) => {
			if (i === ai && j === bi && !a.inserts.has(ai) && !b.inserts.has(bi)) return;
			this.between(entriesOf(a, i, ai), entriesOf(b, j, bi));
		};
		for (const [ai, bi] of pairs) {
			region(ai, bi);
			this.pair(a, ai, b, bi);
			i = ai + 1;
			j = bi + 1;
		}
		region(a.items.length, b.items.length);
	}

	finish(): Block[] {
		if (this.runs.length) throw new Error('A combined story ended inside a paragraph.');
		return this.blocks;
	}
}

function* identity(length: number): Generator<[number, number]> {
	for (let index = 0; index < length; index++) yield [index, index];
}

/** Combines two copies of one story (the body, a table cell, a header, a note or a text box). */
export function combineStory(
	original: readonly Block[],
	revised: readonly Block[],
	context: CompareContext,
): Block[] {
	const story = new CombinedStory(context);
	const before = segmentsOf(original, context, false);
	const after = segmentsOf(revised, context, true);
	let gapA: Side[] = [];
	let gapB: Side[] = [];
	const flush = () => {
		if (!gapA.length && !gapB.length) return;
		const [a, b] = [joinSides(gapA), joinSides(gapB)];
		story.emit(a, b, matchUnits(a, b, context));
		gapA = [];
		gapB = [];
	};
	const keyOf = (side: Side) => side.keys.join('');
	for (const op of diffKeys(before.map(keyOf), after.map(keyOf))) {
		if (op.kind === 'delete') gapA.push(before[op.aIndex]!);
		else if (op.kind === 'insert') gapB.push(after[op.bIndex]!);
		else {
			const a = before[op.aIndex]!;
			const b = after[op.bIndex]!;
			// The same text can still be divided differently (an object's key beside plain text).
			if (a.keys.length !== b.keys.length) {
				gapA.push(a);
				gapB.push(b);
				continue;
			}
			// A paragraph one copy accepted stands in the gap; in the other it is an insertion before
			// this segment.
			if (gapA.length || gapB.length) {
				gapA.push(takeLead(a));
				gapB.push(takeLead(b));
			}
			flush();
			story.emit(a, b, identity(a.items.length));
		}
	}
	flush();
	return story.finish();
}

/**
 * A story only one copy has, its tracked changes kept. `own` also marks what that copy shows
 * without tracking, for a story the combination shows inserted or deleted as a whole.
 */
export function carriedStory(
	blocks: readonly Block[],
	side: 'original' | 'revised',
	context: CompareContext,
	own?: 'insert' | 'delete',
): Block[] {
	const story = new CombinedStory(context);
	for (const segment of segmentsOf(blocks, context, side === 'revised'))
		for (const entry of entriesOf(segment, 0, segment.items.length))
			story[side](entry, entry.state === 'extra' ? own : undefined);
	return story.finish();
}
