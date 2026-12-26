// Test-only: several people work in one stored file for a while, with a clock of its own and a
// service that is slow, locked, unreachable or silent about what it stored, all from one seed. At
// the end nobody's edit may be gone without anybody having been asked. Plain types only, so the
// Office app's tests can load it in Node as it is.
import type {
	DocumentLiveSource,
	DocumentLiveVersion,
	DocumentSaveResult,
	DocumentStoredVersion,
	MergeOverlap,
	StorageConflict,
	StorageMerger,
	StorageWatcher,
	StoredDocument,
	VersionedFile,
	VersionedStorageProvider,
} from 'ooxml-core/embedding';
import { storageConflictOf } from 'ooxml-core/embedding';
import { createLiveDocument, type LiveDocument, type LiveStatus } from '../live-document';

export type Values = Record<string, number>;
export const decode = (bytes: Uint8Array): Values => {
	const { salt: _salt, ...values } = JSON.parse(new TextDecoder().decode(bytes)) as Values;
	return values;
};
const same = (a: Values, b: Values) => {
	const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
	return [...keys].every((key) => a[key] === b[key]);
};

interface Timer {
	at: number;
	id: number;
	run: () => void;
}

/** Time that passes only when everything asked for so far is done. */
class Clock {
	now = 1_000_000;
	#due: Timer[] = [];
	#serial = 0;
	readonly #real = { setTimeout, clearTimeout, now: Date.now };
	readonly #drain = () => new Promise<void>((resolve) => setImmediate(resolve));

	install(): void {
		globalThis.setTimeout = ((run: () => void, ms = 0) => {
			this.#serial += 1;
			this.#due.push({ at: this.now + Math.max(0, ms), id: this.#serial, run });
			return this.#serial;
		}) as unknown as typeof setTimeout;
		globalThis.clearTimeout = ((id: number) => {
			this.#due = this.#due.filter((timer) => timer.id !== id);
		}) as unknown as typeof clearTimeout;
		Date.now = () => this.now;
	}
	restore(): void {
		Object.assign(globalThis, {
			setTimeout: this.#real.setTimeout,
			clearTimeout: this.#real.clearTimeout,
		});
		Date.now = this.#real.now;
	}
	async pass(ms: number): Promise<void> {
		const end = this.now + ms;
		await this.#drain();
		for (;;) {
			let next: Timer | undefined;
			for (const timer of this.#due)
				if (!next || timer.at < next.at || (timer.at === next.at && timer.id < next.id))
					next = timer;
			if (!next || next.at > end) break;
			const { id, at, run } = next;
			this.#due = this.#due.filter((timer) => timer.id !== id);
			this.now = Math.max(this.now, at);
			run();
			await this.#drain();
		}
		this.now = end;
	}
}

interface File extends VersionedFile {
	itemId: string;
	eTag: string;
	content: number;
	access: string;
}
interface Edit {
	at: number;
	who: string;
	key: string;
	value: number;
	/** What the editor showed there before. */
	seen: number | undefined;
	/** It went back to a value that others may still have seen, and changed since. */
	isBack: boolean;
}

export interface WorldOptions {
	/** The service sometimes stores a file and never answers. */
	hasLostAnswers?: boolean;
	/** People give slide shows of it (see {@link SimulatedShow}). */
	hasShows?: boolean;
}

/** The stored file, everybody's edits, and what was asked about them. */
export class World {
	readonly clock = new Clock();
	readonly edits: Edit[] = [];
	/** `key=value` somebody saw in a conflict and decided about, or that a crash took. */
	readonly decided = new Set<string>();
	readonly saves: { who: string; at: number }[] = [];
	/** What their own saves left on their device. */
	readonly kept: { at: number; who: string; values: Values }[] = [];
	/** What happened, for a seed that fails. */
	readonly log: string[] = [];
	isTroubled = true;
	isLocked = false;
	#seed: number;
	#value = 100;
	#file: File = {
		itemId: 'i',
		name: 'Plan.xlsx',
		kind: 'xlsx',
		eTag: 'v1',
		content: 1,
		access: 'write',
	};
	#bytes: Uint8Array;
	readonly #everStored: { at: number; who?: string; values: Values }[] = [
		{ at: 0, values: { s0: 1, s1: 2 } },
	];
	readonly #watchers = new Set<StorageWatcher>();
	readonly options: WorldOptions;

	constructor(seed: number, options: WorldOptions = {}) {
		this.#seed = seed;
		this.options = options;
		this.#bytes = this.encode({ s0: 1, s1: 2 });
	}

	random(): number {
		this.#seed = (this.#seed + 0x6d2b79f5) | 0;
		let t = Math.imul(this.#seed ^ (this.#seed >>> 15), 1 | this.#seed);
		t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
		return ((t ^ (t >>> 14)) >>> 0) / 2 ** 32;
	}
	chance(share: number): boolean {
		return this.random() < share;
	}
	between(least: number, most: number): number {
		return least + Math.floor(this.random() * (most - least + 1));
	}
	wait(least: number, most: number): Promise<void> {
		return new Promise((resolve) => setTimeout(resolve, this.between(least, most)));
	}
	note(text: string): void {
		this.log.push(`${((this.clock.now - 1_000_000) / 1000).toFixed(2)} ${text}`);
	}
	/** As an Office file, no two are written alike. */
	encode(values: Values): Uint8Array {
		const sorted = Object.entries(values).sort(([a], [b]) => (a < b ? -1 : 1));
		const salt = Math.floor(this.random() * 1e9);
		return new TextEncoder().encode(JSON.stringify({ ...Object.fromEntries(sorted), salt }));
	}
	get stored(): Values {
		return decode(this.#bytes);
	}
	get opened(): StoredDocument<File> {
		return { file: { ...this.#file }, bytes: this.#bytes.slice() };
	}
	/** Whether this was the whole file at some time. */
	wasFile(values: Values): boolean {
		return this.#everStored.some((stored) => same(stored.values, values));
	}
	/** Their tab is gone at once, and with it each edit that they had not saved anywhere. */
	crashed(who: string, content: Values): void {
		for (const [key, value] of Object.entries(content)) {
			const edit = this.edits.filter((last) => last.who === who && last.key === key).at(-1);
			const isSaved = (save: { at: number; who?: string; values: Values }) =>
				save.who === who && save.at >= edit!.at && save.values[key] === value;
			if (!edit || edit.value !== value) continue;
			if ([...this.#everStored, ...this.kept].some(isSaved)) continue;
			this.decided.add(`${key}=${value}`).add(`${key}=${edit.seen}`);
		}
	}

	readonly merge: StorageMerger = ({ base, local, remote, choices }) => {
		const [from, mine, theirs] = [decode(base.bytes), decode(local), decode(remote.bytes)];
		const result: Values = {};
		const overlaps: MergeOverlap[] = [];
		for (const key of new Set([...Object.keys(mine), ...Object.keys(theirs)])) {
			const [a, b, c] = [from[key], mine[key], theirs[key]];
			const id = [key, a, b, c].join('|');
			const isBoth = b !== a && c !== a && b !== c;
			if (isBoth && !choices?.[id])
				overlaps.push({ id, part: key, kind: 'edited', where: key, place: [] } as never);
			const value = (isBoth ? choices?.[id] === 'mine' : b !== a) ? b : c;
			if (value !== undefined) result[key] = value;
		}
		return overlaps.length
			? { status: 'unresolved', issues: overlaps.map(({ id }) => id), overlaps }
			: { status: 'merged', bytes: this.encode(result) };
	};

	#changed(): void {
		for (const watcher of this.#watchers)
			setTimeout(
				() => void (this.#watchers.has(watcher) && watcher.check().catch(() => {})),
				this.between(50, 700),
			);
	}
	/** The service rewrote what it knows about the file, not its content. */
	touch(): void {
		this.#file = { ...this.#file, eTag: `v${Number(this.#file.eTag.slice(1)) + 1}` };
		this.#changed();
	}

	async #answer(): Promise<void> {
		await this.wait(5, 400);
		if (!this.isTroubled || !this.chance(0.12)) return;
		const wait = this.chance(0.3) ? { retryAfterMs: this.between(1_000, 20_000) } : {};
		throw Object.assign(new Error('unreachable'), wait);
	}

	provider(who: string): VersionedStorageProvider<File> {
		const stale = new Error('stale');
		return {
			isConflict: (error) => error === stale,
			sameContent: (known, current) => known.content === current.content,
			latest: async () => {
				await this.#answer();
				return { ...this.#file };
			},
			read: async () => {
				await this.#answer();
				return this.opened;
			},
			save: async (file, bytes) => {
				await this.#answer();
				if (this.isLocked) throw Object.assign(new Error('locked'), { code: 'locked' });
				if (file.eTag !== this.#file.eTag) throw stale;
				const eTag = `v${Number(file.eTag.slice(1)) + 1}`;
				const content = this.#file.content + 1;
				this.#file = { ...this.#file, eTag, content };
				this.#bytes = bytes.slice();
				this.#everStored.push({ at: this.clock.now, who, values: this.stored });
				this.saves.push({ who, at: this.clock.now });
				this.note(`${who} stores ${eTag} ${JSON.stringify(this.stored)}`);
				this.#changed();
				await this.wait(1, 200);
				if (this.isTroubled && this.options.hasLostAnswers && this.chance(0.12)) {
					this.note(`${who} never hears of it`);
					throw new Error('no answer');
				}
				return { ...file, eTag, content };
			},
			watch: (_file, watcher) => {
				this.#watchers.add(watcher);
				watcher.connection('push');
				let timer: ReturnType<typeof setTimeout>;
				const ask = () => {
					void watcher.check().catch(() => {});
					timer = setTimeout(ask, 60_000);
				};
				timer = setTimeout(ask, 10);
				return () => {
					clearTimeout(timer);
					this.#watchers.delete(watcher);
				};
			},
		};
	}

	/** Somebody chooses for each overlap of a conflict; undefined where it cannot be chosen. */
	decide(conflict: StorageConflict): Record<string, 'mine' | 'theirs'> | undefined {
		if (!conflict.overlaps) return undefined;
		const choices: Record<string, 'mine' | 'theirs'> = {};
		for (const { id } of conflict.overlaps) {
			const [key, , mine, theirs] = id.split('|');
			choices[id] = this.chance(0.5) ? 'mine' : 'theirs';
			this.decided.add(`${key}=${mine}`).add(`${key}=${theirs}`);
			this.note(`chosen ${id} ${choices[id]}`);
		}
		return choices;
	}
	/** An edit of one key: a new value, or sometimes the one it had before. */
	edit(who: string, content: Values, keys: readonly string[], before: Values): Values {
		const key = keys[this.between(0, keys.length - 1)]!;
		const seen = content[key];
		const old = before[key];
		const isBack = old !== undefined && old !== seen && this.chance(0.3);
		const value = isBack ? old : (this.#value += 1);
		if (seen !== undefined) before[key] = seen;
		this.edits.push({ at: this.clock.now, who, key, value, seen, isBack });
		this.note(`${who} edits ${key}: ${seen} -> ${value}`);
		return { ...content, [key]: value };
	}

	/** The edits that are gone though nobody decided so. */
	get lost(): string[] {
		const final = this.stored;
		return this.edits.flatMap(({ who, key, value, seen, isBack }, index) => {
			const isOver = (gone: number | undefined) => this.decided.has(`${key}=${gone}`);
			const later = this.edits.slice(index + 1).filter((edit) => edit.key === key);
			if (later.some((edit) => edit.seen === value || edit.who === who)) return [];
			// Somebody else saw it and wrote what is there, while its author changed it back and forth.
			const isTheirs = (edit: Edit) =>
				edit.who !== who && edit.key === key && edit.seen === value && edit.value === final[key];
			if (this.edits.some(isTheirs)) return [];
			// Taken back by its author, and there again?
			if (final[key] === seen && seen !== value && !isOver(seen) && !isOver(value))
				return [`${who}: ${key} is ${seen} again, not ${value}`];
			if (final[key] === value || isBack || isOver(value)) return [];
			return [`${who}: ${key} is ${final[key]}, not ${value}`];
		});
	}
}

export interface EditorStorage {
	live: DocumentLiveSource;
	save(bytes: Uint8Array): Promise<DocumentSaveResult | void>;
	status?(status: LiveStatus, isClean: boolean): void;
	edited?(): void;
}

/** A slide show of the file, where each key is a slide. */
export interface SimulatedShow {
	isKeptUpdated: boolean;
	isAtRest: boolean;
	isPlaying: boolean;
	slideId: string;
}

/** The part of `ShowGate` (`pptx/render/show-updates`) that is used here. */
export interface SimulatedGate {
	isMoving(): boolean;
	isHeld(): boolean;
	admit(
		change: (slideId: string | undefined) => {
			isRemoved: boolean;
			isChanged: boolean;
			hasOtherAnimations: boolean;
		},
		isAsked: boolean,
	): void;
	shown(): void;
}

/** What the live glue of each editor does, around a document of a few numbers. */
export class SimulatedEditor {
	content: Values;
	isDirty = false;
	isInUse = false;
	/** The host refuses input, as while the Office app saves. */
	isHeld = false;
	isSaving = false;
	document!: LiveDocument;
	slideShow: SimulatedShow | undefined;
	/** What went wrong while a show was on. */
	readonly wrong: string[] = [];
	/** How often a version was shown during a show. */
	updates = 0;
	/** Every version that was shown, to notice one that comes twice. */
	readonly #shown = new Set<Uint8Array>();
	readonly #gate: SimulatedGate | undefined;
	#revision = 0;
	readonly #before: Values = {};
	readonly #world: World;
	readonly #storage: EditorStorage;
	readonly #who: string;
	readonly #keys: string[];

	constructor(
		world: World,
		who: string,
		content: Values,
		storage: EditorStorage,
		createGate?: (getShow: () => SimulatedShow | undefined) => SimulatedGate,
	) {
		this.#gate = createGate?.(() => this.slideShow);
		this.#world = world;
		this.#who = who;
		this.#storage = storage;
		this.#keys = [`${who}a`, `${who}b`, `${who}c`, 's0', 's1'];
		this.content = content;
		this.#follow();
	}

	get revision(): number {
		return this.#revision;
	}
	#follow(): void {
		const mine = this.#revision;
		const { live, status } = this.#storage;
		this.document = createLiveDocument({
			live,
			merge: this.#world.merge,
			isDirty: () => this.isDirty,
			isBusy: () => this.isInUse || this.isSaving || !!this.#gate?.isMoving(),
			isHeld: () => this.#gate?.isHeld() ?? false,
			canSave: () => true,
			revision: () => this.#revision,
			snapshot: async () => {
				const bytes = this.#world.encode(this.content);
				await this.#world.wait(0, 60);
				return bytes;
			},
			show: (version, isAsked) => this.show(version, isAsked),
			save: () => this.#saveByItself(),
			changed: (now) => status?.(now, !this.isDirty),
		});
		this.#world.note(`${this.#who} follows from ${mine}`);
	}
	/** Another content takes the place of this one: the editor starts afresh. */
	async load(content: Values): Promise<void> {
		await this.#world.wait(0, 80);
		this.document.stop();
		this.content = content;
		this.isDirty = false;
		this.#revision += 1;
		this.#follow();
	}
	async show(
		{ bytes, hasUnsaved = false }: Partial<DocumentLiveVersion> & { bytes: Uint8Array },
		isAsked = false,
	) {
		const revision = this.#revision;
		await this.#world.wait(1, 150);
		if (revision !== this.#revision || this.isInUse) throw new Error('edited');
		const next = decode(bytes);
		this.#gate?.admit((slideId) => {
			const [old, now] = [this.content[slideId!], next[slideId!]];
			const isRemoved = old !== undefined && now === undefined;
			// Every third value comes with other animations.
			return { isRemoved, isChanged: old !== now, hasOtherAnimations: old !== now && now! % 3 === 0 };
		}, isAsked);
		this.#follows(next, isAsked);
		if (this.#shown.has(bytes)) this.wrong.push('a version was shown twice');
		this.#shown.add(bytes);
		this.content = next;
		this.#gate?.shown();
		this.isDirty = hasUnsaved;
		this.#world.note(`${this.#who} shows ${JSON.stringify(this.content)} ${hasUnsaved}`);
		this.#storage.edited?.();
	}
	/** A version arrives during a show: whether it may. */
	#follows(next: Values, isAsked: boolean): void {
		const show = this.slideShow;
		if (!show) return;
		this.updates += 1;
		if (!show.isAtRest) this.wrong.push('a version was shown in a transition');
		if (isAsked) return;
		if (!show.isKeptUpdated) this.wrong.push('a version was shown in a held show');
		else if (show.isPlaying && next[show.slideId] !== this.content[show.slideId])
			this.wrong.push('the slide changed under a video');
	}
	/** Starts a slide show, or does something in the one that runs. */
	present(): void {
		const world = this.#world;
		const { slideShow: show } = this;
		const slideId = this.#keys[world.between(0, this.#keys.length - 1)]!;
		if (!show) {
			this.slideShow = {
				isKeptUpdated: world.chance(0.5),
				isAtRest: true,
				isPlaying: world.chance(0.3),
				slideId,
			};
			world.note(`${this.#who} presents ${JSON.stringify(this.slideShow)}`);
			return;
		}
		const what = world.random();
		if (what < 0.2) {
			// The end, or the window with the show went away in the middle of something.
			this.slideShow = undefined;
			world.note(`${this.#who} ends the show`);
		} else if (what < 0.4) {
			if (!this.document.status.waiting) return;
			world.note(`${this.#who} asks for the update`);
			this.document.updateNow();
		} else if (what < 0.5) show.isKeptUpdated = !show.isKeptUpdated;
		else {
			Object.assign(show, { isAtRest: false, slideId, isPlaying: world.chance(0.3) });
			setTimeout(() => (show.isAtRest = true), world.between(200, 2_500));
		}
	}
	/** What came of a save. */
	async took(revision: number, stored: DocumentStoredVersion | undefined): Promise<void> {
		if (revision !== this.#revision) return;
		this.isDirty = false;
		if (!stored) return;
		try {
			await this.show(stored);
		} catch {
			return;
		}
		stored.shown();
	}
	async #saveByItself(): Promise<void> {
		this.isSaving = true;
		try {
			const revision = this.#revision;
			if (this.#gate?.isHeld()) this.wrong.push('a held show was saved');
			const bytes = this.#world.encode(this.content);
			await this.#world.wait(0, 60);
			const result = await this.#storage.save(bytes);
			await this.took(revision, result?.stored);
		} finally {
			this.isSaving = false;
		}
	}
	markClean(): void {
		this.isDirty = false;
		this.document.refresh();
	}
	edit(): void {
		if (this.isHeld || this.isInUse) return;
		this.content = this.#world.edit(this.#who, this.content, this.#keys, this.#before);
		this.isDirty = true;
		this.#revision += 1;
		this.#storage.edited?.();
		this.document.edited();
	}
}

/** File > Save of an editor that saves to a storage itself: it asks about each conflict. */
export async function saveAndAsk(
	world: World,
	editor: SimulatedEditor,
	save: (bytes: Uint8Array, choices: Record<string, 'mine' | 'theirs'>) => ReturnType<EditorStorage['save']>,
): Promise<void> {
	if (editor.isSaving) return;
	editor.isSaving = true;
	try {
		const { revision } = editor;
		const bytes = world.encode(editor.content);
		const choices: Record<string, 'mine' | 'theirs'> = {};
		for (let round = 0; round < 6; round++) {
			try {
				const result = await save(bytes, choices);
				await editor.took(revision, result?.stored);
				editor.document.saved();
				return;
			} catch (error) {
				const conflict = storageConflictOf(error);
				if (!conflict) return;
				await world.wait(500, 3_000);
				Object.assign(choices, world.decide(conflict));
			}
		}
	} finally {
		editor.isSaving = false;
	}
}

export interface Person {
	readonly editor: SimulatedEditor;
	save(): Promise<void>;
	/** The tab goes away at once and the document is opened again. */
	crash?(): Promise<void>;
	/** Something waits for a save, wherever it is. Default: whether the editor has unsaved edits. */
	isUnsaved?(): boolean;
	/** Wrong at the end, apart from the stored file. */
	problems?(): string[];
}

/** Lets everybody work for a while, then settles everything and returns what is wrong. */
export async function simulate(world: World, people: readonly Person[]): Promise<string[]> {
	const { clock } = world;
	const act = (person: Person) => {
		const { editor } = person;
		const what = world.random();
		if (what < 0.72) editor.edit();
		else if (what < 0.79) void person.save();
		else if (what < 0.84) {
			editor.isInUse = true;
			setTimeout(() => (editor.isInUse = false), world.between(200, 4_000));
		} else if (what < 0.87) {
			world.isLocked = true;
			setTimeout(() => (world.isLocked = false), world.between(1_000, 15_000));
		} else if (what < 0.9) world.touch();
		else if (what < 0.92) {
			editor.document.setEnabled(false);
			setTimeout(() => editor.document.setEnabled(true), world.between(500, 9_000));
		} else if (what < 0.94) void person.crash?.();
		else if (world.options.hasShows) editor.present();
	};
	const end = clock.now + world.between(20_000, 60_000);
	for (const person of people) {
		const { editor } = person;
		const next = () => {
			if (clock.now >= end) return;
			act(person);
			setTimeout(next, world.chance(0.6) ? world.between(80, 900) : world.between(900, 7_000));
		};
		setTimeout(next, world.between(100, 3_000));
		if (!world.options.hasShows) continue;
		const present = () => {
			if (clock.now >= end) return;
			editor.present();
			setTimeout(present, world.between(300, 6_000));
		};
		setTimeout(present, world.between(100, 9_000));
	}
	await clock.pass(75_000);
	world.isTroubled = false;
	world.note('settles');
	for (const { editor } of people) editor.slideShow = undefined;
	await clock.pass(130_000);
	for (let round = 0; round < 8; round++) {
		for (const person of people)
			if ((person.isUnsaved?.() ?? person.editor.isDirty) || person.editor.document.status.state === 'conflict')
				await Promise.all([person.save(), clock.pass(60_000)]);
		await clock.pass(130_000);
	}
	const before = world.saves.length;
	await clock.pass(600_000);
	const wrong = [...world.lost];
	if (world.saves.length > before) wrong.push(`${world.saves.length - before} saves at rest`);
	people.forEach((person, index) => {
		const { editor } = person;
		if (editor.isDirty) wrong.push(`${index} is unsaved`);
		if (!same(editor.content, world.stored))
			wrong.push(`${index} shows ${JSON.stringify(editor.content)}`);
		if (editor.document.status.state !== 'live')
			wrong.push(`${index} is ${editor.document.status.state}`);
		if (editor.document.status.waiting) wrong.push(`${index} still waits`);
		wrong.push(...editor.wrong, ...(person.problems?.() ?? []));
		editor.document.stop();
	});
	return wrong;
}
