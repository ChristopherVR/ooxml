// Saving a document that was shared. The check of a co-author's markup (`withOwnMarkup`) does not
// compare every value with what its writer takes, and one drawing of a co-author that a writer
// refuses must not keep the user from saving the rest. So when a save fails, it is tried without the
// drawings that came from others, the ones that make it fail are looked for, and only those are
// written as their text. A drawing of the user, or one that may be theirs, is never left out: then
// the save fails, and the file stays as it is.
import type { DocumentModel, TextRun } from 'ooxml-core/docx';
import { runWithDrawingText, withOwnMarkup, type OwnMarkup } from 'ooxml-core/docx/ui';

/** How often, and for how many milliseconds, one save is tried. */
const MAX_TRIES = 64;
const MAX_TIME = 5000;
/** Drawings of others to know at once; an older one counts as the user's. */
const MAX_RECEIVED = 1000;

/** `value` with each run that holds a drawing as `map` gives it; the same object when none changes. */
function mapDrawings(value: unknown, map: (run: TextRun) => TextRun, inRuns = false): unknown {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return value;
	if (Array.isArray(value)) {
		const items = value.map((item) => mapDrawings(item, map, inRuns));
		return items.some((item, index) => item !== value[index]) ? items : value;
	}
	if (inRuns && 'image' in value && value.image) {
		const run = map(value as TextRun);
		if (run !== value) return run;
	}
	let result = value as Record<string, unknown>;
	for (const [key, item] of Object.entries(value)) {
		const mapped = mapDrawings(item, map, key === 'runs');
		if (mapped === item) continue;
		if (result === value) result = { ...result };
		result[key] = mapped;
	}
	return result;
}

const without = (model: DocumentModel, drawings: ReadonlySet<string>): DocumentModel =>
	drawings.size
		? (mapDrawings(model, (run) =>
				drawings.has(JSON.stringify(run.image)) ? runWithDrawingText(run) : run,
			) as DocumentModel)
		: model;

/** The runs of `part` with a drawing, by the drawing as text. */
function drawingsOf(part: unknown): Map<string, TextRun> {
	const found = new Map<string, TextRun>();
	mapDrawings(part, (run) => {
		found.set(JSON.stringify(run.image), run);
		return run;
	});
	return found;
}

/** The fields of `model`, and the items of its lists, that `other` does not share. */
function partsNotIn(model: DocumentModel, other: DocumentModel): unknown[] {
	const theirs = other as unknown as Record<string, unknown>;
	return Object.entries(model).flatMap(([key, value]) => {
		const same = theirs[key];
		if (value === same) return [];
		if (!Array.isArray(value) || !Array.isArray(same)) return [value];
		const shared = new Set<unknown>(same);
		return value.filter((item) => !shared.has(item));
	});
}

const halves = (items: readonly string[]) => {
	const middle = items.length >> 1;
	return middle ? [items.slice(middle), items.slice(0, middle)] : [];
};
const sameItems = (one: Iterable<unknown>, other: readonly unknown[]) => {
	const items = [...one];
	return items.length === other.length && items.every((item, index) => item === other[index]);
};

/** The drawings of one shared document that came from others, and its saves. */
export class SharedDrawings {
	private readonly own = new Set<string>();
	private readonly foreign = new Map<string, TextRun>();
	/** The drawings that made a save fail, so that the next one starts without. */
	private left: ReadonlySet<string> = new Set();
	/** What could not be saved either way: not tried again while it is the same. */
	private failed?: { drawings: readonly string[]; blocks?: DocumentModel['blocks'] } | undefined;

	/** `models` are the document before anybody else could change it. */
	constructor(models: readonly (Partial<DocumentModel> | undefined)[]) {
		for (const model of models) this.addOwn(model);
	}

	addOwn(model: Partial<DocumentModel> | undefined): void {
		for (const drawing of drawingsOf(model).keys()) {
			this.own.add(drawing);
			this.foreign.delete(drawing);
		}
	}

	/** Notes the drawings that a change of somebody else brought, from `before` to `after`. */
	received(before: DocumentModel, after: DocumentModel): void {
		const added = drawingsOf(partsNotIn(after, before));
		// What was there is the user's own unless it was received; they may get it back from others.
		for (const drawing of drawingsOf(partsNotIn(before, after)).keys())
			if (!this.foreign.has(drawing)) this.own.add(drawing);
		for (const [drawing, run] of added) if (!this.own.has(drawing)) this.foreign.set(drawing, run);
		for (const drawing of this.foreign.keys()) {
			if (this.foreign.size <= MAX_RECEIVED) break;
			this.foreign.delete(drawing);
			this.own.add(drawing);
		}
	}

	/** The drawings of `model` that came from others, as the check leaves them. */
	private foreignIn(model: DocumentModel, own: OwnMarkup): string[] {
		const blocks = [{ type: 'paragraph' as const, id: '', runs: [...this.foreign.values()] }];
		const checked = drawingsOf(withOwnMarkup({ blocks } as unknown as DocumentModel, own));
		return [...drawingsOf(model).keys()].filter(
			(drawing) => checked.has(drawing) && !this.own.has(drawing),
		);
	}

	/**
	 * What `save` gives for `model`, checked against `own`. The drawings of others that it cannot
	 * save are written as their text, which `onLeftOut` is told.
	 */
	async save(
		own: OwnMarkup,
		model: DocumentModel,
		save: (model: DocumentModel) => Promise<Uint8Array>,
		onLeftOut: () => void,
	): Promise<Uint8Array> {
		const first = without(model, this.left);
		if (first !== model) onLeftOut();
		try {
			return await save(first);
		} catch (error) {
			const drawings = this.foreignIn(first, own);
			if (!drawings.length || this.failedBefore(drawings, model)) throw error;
			return this.search(model, drawings, save, onLeftOut, error);
		}
	}

	private failedBefore(drawings: readonly string[], { blocks }: DocumentModel): boolean {
		const { failed } = this;
		if (!failed || !sameItems(failed.drawings, drawings)) return false;
		return !failed.blocks || sameItems(failed.blocks, blocks);
	}

	/** Saves `model` without those of `drawings` that make it fail; else throws `error`. */
	private async search(
		model: DocumentModel,
		drawings: readonly string[],
		save: (model: DocumentModel) => Promise<Uint8Array>,
		onLeftOut: () => void,
		error: unknown,
	): Promise<Uint8Array> {
		const attempt = (left: ReadonlySet<string>) =>
			(async () => save(without(model, left)))().catch(() => undefined);
		const end = Date.now() + MAX_TIME;
		let left = new Set([...this.left, ...drawings]);
		let bytes = await attempt(left);
		if (!bytes) {
			// Something else is the reason, which an edit may take away.
			this.failed = { drawings, blocks: model.blocks };
			throw error;
		}
		const groups = halves(drawings);
		for (let group = groups.pop(), tries = 1; group; group = groups.pop(), tries++) {
			if (tries >= MAX_TRIES || Date.now() > end) {
				this.failed = { drawings };
				throw error;
			}
			const back = new Set(group);
			const fewer = new Set([...left].filter((drawing) => !back.has(drawing)));
			const saved = await attempt(fewer);
			if (saved) [bytes, left] = [saved, fewer];
			else groups.push(...halves(group));
		}
		this.left = left;
		this.failed = undefined;
		onLeftOut();
		return bytes;
	}
}
