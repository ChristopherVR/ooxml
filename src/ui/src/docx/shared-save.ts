// Saving a document that was shared. The check of a co-author's markup (`withOwnMarkup`) does not
// compare every value with what its writer takes, and one drawing of a co-author that a writer
// refuses must not keep the user from saving the rest. So when a save fails, it is tried without the
// drawings that came from others, the ones that make it fail are looked for, and only those are
// written as their text. A drawing of the user, or one that may be theirs, is never left out: then
// the save fails, and the file stays as it is. An error that passes (memory, a picture on its way)
// proves nothing: a save is tried again before anything is left out, and what was left out is tried
// again with every save. The user is told of what is not in the file.
import {
	DRAWINGS_AS_TEXT_MESSAGE,
	DRAWINGS_NOT_HERE_MESSAGE,
	LEFT_OUT_MESSAGE,
} from 'ooxml-core/collab';
import type { DocumentModel, PendingMediaPart } from 'ooxml-core/docx';
import { withOwnMarkup, type OwnMarkup } from 'ooxml-core/docx/ui';
import {
	changedDrawings,
	digestOf,
	drawingRuns,
	drawingsOf,
	leftOutOf,
	listed,
	pastedElsewhere,
	withoutDrawings,
	type LeftOut,
} from './shared-drawings';

/** For how many of the milliseconds of a minute drawings that make a save fail are looked for. */
const MAX_TIME = 2000;
const MINUTE = 60_000;
/** Drawings of others to know at once; an older one counts as the user's. */
const MAX_RECEIVED = 1000;
/** Drawings of the user to know at once, so that one that others send back stays theirs. */
const MAX_OWN = 20_000;
/** Things the user was told of; a repeated message is better than none. */
const MAX_TOLD = 10_000;

/** Takes the oldest of `items` away until there are `max`, each of which `dropped` is told. */
function trim(items: Set<string>, max: number, dropped?: (item: string) => void): void {
	for (const item of items) {
		if (items.size <= max) return;
		items.delete(item);
		dropped?.(item);
	}
}

const halves = (items: readonly string[]) => {
	const middle = items.length >> 1;
	return middle ? [items.slice(middle), items.slice(0, middle)] : [];
};
const sameItems = (one: readonly unknown[], other: readonly unknown[]) =>
	one.length === other.length && one.every((item, index) => item === other[index]);

/** One document to save. */
export interface SharedSave {
	/** The markup of the user's own document. */
	own: OwnMarkup;
	/** The document as it is shared. */
	raw: DocumentModel;
	/** The document that `withOwnMarkup` made of it. */
	checked: DocumentModel;
	/** What is written: `checked`, with other settings perhaps. */
	model: DocumentModel;
	write(model: DocumentModel): Promise<Uint8Array>;
	/** Whether what is written is only a copy: the user is told again when their file is saved. */
	copy: boolean;
	/** Whether a drawing can be the reason for an error; else the format is, and nothing is tried. */
	search: boolean;
	/** What was pasted here, for the save. */
	pending: ReadonlyMap<string, PendingMediaPart>;
	/** Tells the user what is not in the file, before they get it; `names` are of drawings in it. */
	tell(messages: readonly string[], names?: string): void;
}

/** The drawings of one shared document that came from others, and its saves. */
export class SharedDrawings {
	private readonly own = new Set<string>();
	private readonly foreign = new Set<string>();
	/** The drawings written as their text, so that the next save starts without. */
	private left: ReadonlySet<string> = new Set();
	/** Those of `left` that may be written after all: groups to try together. */
	private untried: (readonly string[])[] = [];
	/** The drawings of the last save: not suspected first when the next one fails. */
	private written: ReadonlySet<string> = new Set();
	/** What could not be saved either way: not tried again for a minute while it is the same. */
	private failed?:
		| { drawings: readonly string[]; blocks: DocumentModel['blocks']; until: number }
		| undefined;
	/** What the user was told of when a copy was saved, and when their file was. */
	private readonly told = { copy: new Set<string>(), file: new Set<string>() };
	/** What the last save told of for the first time. */
	private news: string[] = [];
	/** When the minute began, and what tries took in it, all and the last one. */
	private time = { since: 0, spent: 0, last: 0 };

	/** `models` are the document before anybody else could change it. */
	constructor(models: readonly (Partial<DocumentModel> | undefined)[]) {
		for (const model of models) this.addOwn(model);
	}

	addOwn(model: Partial<DocumentModel> | undefined): void {
		for (const drawing of drawingsOf(model)) {
			this.own.add(drawing);
			this.foreign.delete(drawing);
		}
	}

	/** Notes the drawings that a change of somebody else brought, from `before` to `after`. */
	received(before: DocumentModel, after: DocumentModel): void {
		const { gone, come } = changedDrawings(before, after);
		// What was there is the user's own unless it was received; they may get it back from others.
		// One that somebody copied is still there, perhaps made by the user since the last change.
		const had = come.length ? drawingsOf(before) : [];
		for (const drawing of [...gone, ...had]) if (!this.foreign.has(drawing)) this.own.add(drawing);
		for (const drawing of come) if (!this.own.has(drawing)) this.foreign.add(drawing);
		trim(this.foreign, MAX_RECEIVED, (drawing) => this.own.add(drawing));
		trim(this.own, MAX_OWN);
	}

	/** Notes the drawings that the user took away: they may bring them back, or others a copy. */
	edited(before: DocumentModel, after: DocumentModel): void {
		for (const drawing of changedDrawings(before, after).gone)
			if (!this.foreign.has(drawing)) this.own.add(drawing);
		trim(this.own, MAX_OWN);
	}

	/** The bytes of the last save did not become a file: the next save tells the same again. */
	notSaved(): void {
		for (const told of Object.values(this.told)) for (const item of this.news) told.delete(item);
		this.news = [];
	}

	/** The pictures of the document changed: a drawing that needed one may be written now. */
	mediaChanged(): void {
		this.failed = undefined;
		this.untried = [];
	}

	/** The drawings of `raw` that came from others, as the check leaves them. */
	private foreignIn(raw: DocumentModel, own: OwnMarkup): Set<string> {
		const runs = drawingRuns(raw).filter(({ image }) => this.foreign.has(digestOf(image)));
		if (!runs.length) return new Set();
		const blocks = [{ type: 'paragraph' as const, id: '', runs }];
		const found = drawingsOf(withOwnMarkup({ blocks } as unknown as DocumentModel, own));
		for (const drawing of found) if (this.own.has(drawing)) found.delete(drawing);
		return found;
	}

	/** The bytes of `model`. The drawings of others that cannot be saved are written as their text. */
	async save(save: SharedSave): Promise<Uint8Array> {
		const { own, raw, checked, model, write } = save;
		const missing = pastedElsewhere(raw, save.pending);
		const omitted = { ...leftOutOf(raw, checked, missing), missing };
		this.news = [];
		if (!save.search) {
			const bytes = await write(model);
			this.report(omitted, save);
			return bytes;
		}
		const present = this.foreign.size ? drawingsOf(model) : new Set<string>();
		let left = new Set(
			[...this.left].filter((drawing) => present.has(drawing) && !this.own.has(drawing)),
		);
		let bytes: Uint8Array;
		try {
			bytes = await write(withoutDrawings(model, left));
			if (!this.untried.length && left.size) this.untried = [[...left]];
		} catch (error) {
			const foreign = [...this.foreignIn(raw, own)].filter(
				(drawing) => present.has(drawing) && !left.has(drawing),
			);
			const saved = await this.withoutSome(foreign, left, model, write);
			if (!saved) throw error;
			[bytes, left] = [saved.bytes, saved.left];
		}
		[bytes, left] = await this.narrow(bytes, left, model, write);
		// One that is not in this document, a copy perhaps, stays known for the document that has it.
		const elsewhere = [...this.left].filter((drawing) => !present.has(drawing));
		const known = new Set([...elsewhere, ...left]);
		trim(known, MAX_RECEIVED);
		this.left = known;
		this.written = new Set([...present].filter((drawing) => !left.has(drawing)));
		this.failed = undefined;
		// The user is told again of one that was saved after all, should it be lost later.
		for (const told of Object.values(this.told))
			for (const drawing of this.written) told.delete(drawing);
		for (const { image } of left.size ? drawingRuns(model) : [])
			if (left.has(digestOf(image)) && !missing.has(image?.drawingId ?? ''))
				omitted.drawings.add(digestOf(image));
		this.report(omitted, save);
		return bytes;
	}

	/** Saves once more, and then without drawings of `foreign`: those that are new since the last save, else all. */
	private async withoutSome(
		foreign: readonly string[],
		left: ReadonlySet<string>,
		model: DocumentModel,
		write: SharedSave['write'],
	): Promise<{ bytes: Uint8Array; left: Set<string> } | undefined> {
		const { failed } = this;
		if (!foreign.length) return undefined;
		if (
			failed &&
			Date.now() < failed.until &&
			sameItems(failed.drawings, foreign) &&
			(sameItems(failed.blocks, model.blocks) || !this.hasTime())
		)
			return undefined;
		const again = await this.attempt(model, left, write);
		if (again) return { bytes: again, left: new Set(left) };
		const fresh = foreign.filter((drawing) => !this.written.has(drawing));
		for (const some of fresh.length && fresh.length < foreign.length
			? [fresh, foreign]
			: [foreign]) {
			const without = new Set([...left, ...some]);
			const bytes = await this.attempt(model, without, write);
			if (!bytes) continue;
			this.untried.push(...halves(some));
			return { bytes, left: without };
		}
		// Something else is the reason, which an edit may take away.
		this.failed = { drawings: foreign, blocks: model.blocks, until: Date.now() + MINUTE };
		return undefined;
	}

	/** Puts back what can be saved of `left`, as far as the time of this minute allows. */
	private async narrow(
		bytes: Uint8Array,
		left: Set<string>,
		model: DocumentModel,
		write: SharedSave['write'],
	): Promise<[Uint8Array, Set<string>]> {
		while (this.untried.length && this.hasTime()) {
			const group = this.untried.pop()!.filter((drawing) => left.has(drawing));
			if (!group.length) continue;
			const back = new Set(group);
			const fewer = new Set([...left].filter((drawing) => !back.has(drawing)));
			const saved = await this.attempt(model, fewer, write);
			if (saved) [bytes, left] = [saved, fewer];
			else this.untried.push(...halves(group));
		}
		return [bytes, left];
	}

	private async attempt(
		model: DocumentModel,
		left: ReadonlySet<string>,
		write: SharedSave['write'],
	): Promise<Uint8Array | undefined> {
		const { time } = this;
		const start = Date.now();
		if (start - time.since >= MINUTE) Object.assign(time, { since: start, spent: 0 });
		try {
			return await write(withoutDrawings(model, left));
		} catch {
			return undefined;
		} finally {
			time.last = Date.now() - start;
			time.spent += time.last;
		}
	}

	/** Whether one more try fits in this minute; one always does, or a slow document never gets on. */
	private hasTime(): boolean {
		const { since, spent, last } = this.time;
		return Date.now() - since >= MINUTE || !spent || spent + last <= MAX_TIME;
	}

	/** Tells of what the user was not told yet. */
	private report(
		{ drawings, other, missing }: LeftOut & { missing: ReadonlyMap<string, string> },
		{ copy, tell }: SharedSave,
	): void {
		const told = copy ? this.told.copy : this.told.file;
		const news = (items: Iterable<string>) => [...items].some((item) => !told.has(item));
		const messages = [
			...(news(drawings) ? [DRAWINGS_AS_TEXT_MESSAGE] : []),
			...(news(other) ? [LEFT_OUT_MESSAGE] : []),
			...(news(missing.keys()) ? [DRAWINGS_NOT_HERE_MESSAGE] : []),
		];
		const all = [...drawings, ...other, ...missing.keys()];
		this.news = all.filter((item) => !told.has(item));
		for (const known of copy ? [told] : [told, this.told.copy]) {
			for (const item of all) known.add(item);
			trim(known, MAX_TOLD);
		}
		if (!messages.length) return;
		if (missing.size) tell(messages, listed(missing.values()));
		else tell(messages);
	}
}
