import { spellingTokens } from 'ooxml-core/text';
import type { SpellingProvider } from 'ooxml-core/embedding';
import { html } from 'lit';
import type { ProofingLabel } from './proofing-strings';
import type { ProofingPage, ProofingPageHost } from './proofing-dialog';
import { CHANGED, ServiceRequest, wordList } from './service-request';

/** One place in a piece's text, with the word found there. */
export interface SpellingSpot {
	readonly piece: number;
	readonly word: string;
	readonly start: number;
	readonly end: number;
}

/**
 * A document as Spelling walks it: numbered pieces of plain text, the caret's piece first. Others
 * may edit it meanwhile: a piece keeps its number, and new pieces take the next ones.
 */
export interface SpellingDocument {
	readonly size: number;
	readonly canEdit: boolean;
	/** The text of a piece now; undefined once it is gone. */
	text(piece: number): string | undefined;
	/** Shows the word in the document. */
	reveal(spot: SpellingSpot): void;
	/** Puts `value` at every spot, as one step to undo. False when the document refused it. */
	replace(spots: readonly SpellingSpot[], value: string): boolean;
}

/** Words sent to the service at once. */
const CHUNK = 400;

/** Review > Spelling with a host's spelling service. */
export class SpellingPage implements ProofingPage {
	readonly heading = 'Spelling';
	readonly #unknown = new Map<string, string[]>();
	/** The words the service has seen. */
	readonly #asked = new Set<string>();
	readonly #ignored: Set<string>;
	#piece = 0;
	#offset = 0;
	#current: SpellingSpot | undefined;
	#change = '';
	#failed: ProofingLabel | undefined;
	readonly #request = new ServiceRequest();

	constructor(
		private readonly provider: SpellingProvider,
		private readonly language: string,
		private readonly document: SpellingDocument,
		private readonly openDictionary?: () => void,
		/** The words to pass over, shared with the marks in the text where there are any. */
		ignored?: Set<string>,
	) {
		this.#ignored = ignored ?? new Set();
	}

	/** Every word worth checking in one piece. */
	#words(piece: number): SpellingSpot[] {
		return spellingTokens(this.document.text(piece) ?? '').map(({ word, start }) => ({
			piece,
			word,
			start,
			end: start + word.length,
		}));
	}

	get status(): ProofingLabel | undefined {
		return this.#failed ?? this.#request.status;
	}

	open(host: ProofingPageHost): void {
		this.#next(host);
	}

	/** Asks the service about every word it has not seen, then goes on. */
	#check(host: ProofingPageHost): void {
		const ask = new Set<string>();
		for (let piece = 0; piece < this.document.size; piece++)
			for (const { word } of this.#words(piece)) if (!this.#asked.has(word)) ask.add(word);
		const words = [...ask];
		void this.#request
			.run(
				host,
				'Checking...',
				async (signal) => {
					const found = new Map<string, string[]>();
					for (let at = 0; at < words.length && !signal.aborted; at += CHUNK) {
						const answer = await this.provider.check(words.slice(at, at + CHUNK), {
							language: this.language,
							signal,
						});
						for (const [word, list] of Object.entries(answer ?? {}))
							found.set(word, wordList(list));
					}
					return found;
				},
				(found) => {
					for (const word of words) this.#asked.add(word);
					for (const [word, list] of found) this.#unknown.set(word, list);
					return undefined;
				},
			)
			.then(() => {
				// Not after an error, nor when the dialog closed.
				if (!host.signal.aborted && !this.#request.status) this.#next(host);
			});
	}

	/** Goes to the next word to look at, and says when there is none. */
	#next(host: ProofingPageHost): void {
		this.#current = undefined;
		this.#request.status = undefined;
		for (; this.#piece < this.document.size; this.#piece++, this.#offset = 0) {
			const next = this.#words(this.#piece).find(
				({ word, start }) =>
					start >= this.#offset &&
					!this.#ignored.has(word) &&
					(this.#unknown.has(word) || !this.#asked.has(word)),
			);
			if (!next) continue;
			// The document has text from after the last check.
			if (!this.#asked.has(next.word)) return this.#check(host);
			this.#current = next;
			this.#change = this.#unknown.get(next.word)?.[0] ?? '';
			this.document.reveal(next);
			return host.refresh();
		}
		this.#request.status = 'The spelling check is complete.';
		host.refresh();
	}

	#step(host: ProofingPageHost): void {
		this.#failed = undefined;
		this.#next(host);
	}

	#ignore(host: ProofingPageHost, all: boolean): void {
		const current = this.#current;
		if (!current) return;
		if (all) this.#ignored.add(current.word);
		this.#offset = current.end;
		this.#step(host);
	}

	#apply(host: ProofingPageHost, all: boolean): void {
		const current = this.#current;
		const change = this.#change;
		if (!current || !change) return;
		const spots = [current];
		if (all)
			for (let piece = 0; piece < this.document.size; piece++)
				for (const found of this.#words(piece))
					if (
						found.word === current.word &&
						(found.piece !== current.piece || found.start !== current.start)
					)
						spots.push(found);
		// The word may have moved or gone since it was shown: its piece is read again then.
		const { piece, start, end, word } = current;
		const there = this.document.text(piece)?.slice(start, end) === word;
		if (!there || !this.document.replace(spots, change)) {
			this.#offset = there ? end : 0;
			this.#failed = CHANGED;
			this.#next(host);
			return;
		}
		// The user chose this spelling. Places changed before this one moved it.
		this.#ignored.add(change);
		const before = spots.filter((spot) => spot.piece === piece && spot.start < start).length;
		this.#offset = end + (change.length - word.length) * (before + 1);
		this.#step(host);
	}

	async #add(host: ProofingPageHost): Promise<void> {
		const word = this.#current?.word;
		if (!word) return;
		try {
			await this.provider.addWord?.(word, this.language);
			this.#ignored.add(word);
			if (this.#current?.word === word) this.#step(host);
		} catch {
			this.#failed = 'The word could not be added to the dictionary.';
			host.refresh();
		}
	}

	body(host: ProofingPageHost) {
		const { text } = host;
		const word = this.#current?.word ?? '';
		return html`<label
				>${text('Not in dictionary')}<input type="text" readonly .value=${word}
			/></label>
			<label
				>${text('Change to')}<input
					type="text"
					?disabled=${!word || !this.document.canEdit}
					.value=${this.#change}
					@input=${(event: Event) => {
						this.#change = (event.currentTarget as HTMLInputElement).value;
						host.refresh();
					}}
			/></label>
			<div class="actions" role="group" aria-label=${text('Suggestions')}>
				${(this.#unknown.get(word) ?? []).slice(0, 8).map(
					(suggestion) =>
						html`<button
							type="button"
							?disabled=${!this.document.canEdit}
							@click=${() => {
								this.#change = suggestion;
								host.refresh();
							}}
						>
							${suggestion}
						</button>`,
				)}
			</div>`;
	}

	actions(host: ProofingPageHost) {
		const button = (label: ProofingLabel, run: () => void, off = false) =>
			html`<button type="button" ?disabled=${!this.#current || off} @click=${run}>
				${host.text(label)}
			</button>`;
		const noChange = !this.document.canEdit || !this.#change;
		return html`${
			this.openDictionary
				? html`<button type="button" @click=${this.openDictionary}>
						${host.text('Custom Dictionary')}
					</button>`
				: ''
		}
		${button('Ignore Once', () => this.#ignore(host, false))}
		${button('Ignore All', () => this.#ignore(host, true))}
		${button('Add to Dictionary', () => void this.#add(host), !this.provider.addWord)}
		${button('Change', () => this.#apply(host, false), noChange)}
		${button('Change All', () => this.#apply(host, true), noChange)}`;
	}
}

/** Options > Proofing > Custom Dictionary. */
export class DictionaryPage implements ProofingPage {
	readonly heading = 'Custom Dictionary';
	#words: string[] = [];
	#word = '';
	readonly #request = new ServiceRequest();

	constructor(
		private readonly provider: SpellingProvider,
		private readonly language: string,
	) {}

	get status(): ProofingLabel | undefined {
		return this.#request.status;
	}

	open(host: ProofingPageHost): void {
		this.#run(host, async () => undefined);
	}

	/** Changes the dictionary, then reads it again: the service owns the list. */
	#run(host: ProofingPageHost, change: () => void | Promise<void>): void {
		void this.#request.run(
			host,
			'Looking up...',
			async () => {
				await change();
				return this.provider.userWords?.(this.language);
			},
			(answer) => {
				this.#words = Array.isArray(answer)
					? answer.filter((word) => typeof word === 'string').slice(0, 5000)
					: [];
				return this.#words.length ? undefined : 'The dictionary is empty.';
			},
		);
	}

	#add(host: ProofingPageHost): void {
		const word = this.#word.trim();
		if (!word || !this.provider.addWord) return;
		this.#word = '';
		this.#run(host, () => this.provider.addWord?.(word, this.language));
	}

	body(host: ProofingPageHost) {
		const { text } = host;
		const { addWord, removeWord } = this.provider;
		return html`<div class="row" ?hidden=${!addWord}>
				<label
					>${text('Word')}<input
						type="text"
						maxlength="100"
						.value=${this.#word}
						@input=${(event: Event) => {
							this.#word = (event.currentTarget as HTMLInputElement).value;
						}}
						@keydown=${(event: KeyboardEvent) => {
							if (event.key === 'Enter') this.#add(host);
						}}
				/></label>
				<button type="button" @click=${() => this.#add(host)}>${text('Add')}</button>
			</div>
			<ul aria-label=${text('Words you added')}>
				${this.#words.map(
					(word) =>
						html`<li>
							<span>${word}</span>
							<button
								type="button"
								aria-label=${text('Remove {word}', word)}
								?disabled=${!removeWord}
								@click=${() =>
									this.#run(host, () => this.provider.removeWord?.(word, this.language))}
							>
								×
							</button>
						</li>`,
				)}
			</ul>`;
	}
}
