import type { ThesaurusProvider, TranslationProvider } from 'ooxml-core/embedding';
import { html } from 'lit';
import type { ProofingLabel } from './proofing-strings';
import type { ProofingPage, ProofingPageHost } from './proofing-dialog';
import { ServiceRequest, wordList } from './service-request';

/** The text a command works on, and how to put another in its place. */
export interface ProofingSource {
	readonly text: string;
	/** False when the document changed since. Absent: the text cannot be replaced. */
	replace?: ((value: string) => boolean) | undefined;
}

const CHANGED: ProofingLabel = 'The text has changed since, so nothing was replaced.';
const valueOf = (event: Event) => (event.currentTarget as HTMLInputElement).value;

/** Replaces the source and closes, or says why nothing happened. */
function replaceSource(source: ProofingSource, value: string, host: ProofingPageHost) {
	if (source.replace?.(value)) {
		host.close();
		return undefined;
	}
	return CHANGED;
}

/** Review > Thesaurus. */
export class ThesaurusPage implements ProofingPage {
	readonly heading = 'Thesaurus';
	#word: string;
	#found: string[] = [];
	readonly #request = new ServiceRequest();

	constructor(
		private readonly provider: ThesaurusProvider,
		private readonly language: string,
		private readonly source: ProofingSource,
	) {
		this.#word = source.text;
	}

	get status(): ProofingLabel | undefined {
		return this.#request.status;
	}

	open(host: ProofingPageHost): void {
		if (this.#word) this.#lookUp(host);
		else this.#request.status = 'Select a word first.';
	}

	#lookUp(host: ProofingPageHost): void {
		const word = this.#word.trim();
		if (!word) return;
		this.#found = [];
		void this.#request.run(
			host,
			'Looking up...',
			(signal) => this.provider.lookup(word, { language: this.language, signal }),
			(answer) => {
				this.#found = wordList(answer);
				return this.#found.length ? undefined : 'No synonyms found.';
			},
		);
	}

	body(host: ProofingPageHost) {
		const { text } = host;
		return html`<div class="row">
				<label
					>${text('Word')}<input
						type="text"
						.value=${this.#word}
						@input=${(event: Event) => {
							this.#word = valueOf(event);
						}}
						@keydown=${(event: KeyboardEvent) => {
							if (event.key === 'Enter') this.#lookUp(host);
						}}
				/></label>
				<button type="button" @click=${() => this.#lookUp(host)}>${text('Look up')}</button>
			</div>
			<ul aria-label=${text('Synonyms')}>
				${this.#found.map(
					(word) =>
						html`<li>
							<span>${word}</span>
							<button
								type="button"
								aria-label=${`${text('Replace')}: ${word}`}
								?disabled=${!this.source.replace}
								@click=${() => {
									this.#request.status = replaceSource(this.source, word, host);
									host.refresh();
								}}
							>
								${text('Replace')}
							</button>
						</li>`,
				)}
			</ul>`;
	}
}

/** Review > Translate. */
export class TranslatePage implements ProofingPage {
	readonly heading = 'Translate';
	#to: string;
	#result = '';
	readonly #request = new ServiceRequest();

	constructor(
		private readonly provider: TranslationProvider,
		private readonly language: string,
		private readonly source: ProofingSource,
	) {
		this.#to = provider.languages[0]?.code ?? '';
		if (!source.text) this.#request.status = 'Select the text to translate first.';
	}

	get status(): ProofingLabel | undefined {
		return this.#request.status;
	}

	#translate(host: ProofingPageHost): void {
		this.#result = '';
		void this.#request.run(
			host,
			'Translating...',
			(signal) =>
				this.provider.translate(this.source.text, { to: this.#to, from: this.language, signal }),
			(answer) => {
				this.#result = typeof answer === 'string' ? answer : '';
				return undefined;
			},
		);
	}

	body(host: ProofingPageHost) {
		const { text } = host;
		return html`<label
				>${text('Text')}<textarea rows="4" readonly .value=${this.source.text}></textarea>
			</label>
			<div class="row">
				<label
					>${text('Translate to')}<select
						@change=${(event: Event) => {
							this.#to = valueOf(event);
						}}
					>
						${this.provider.languages.map(
							({ code, name }) =>
								html`<option value=${code} ?selected=${code === this.#to}>${name}</option>`,
						)}
					</select></label
				>
				<button type="button" ?disabled=${!this.source.text} @click=${() => this.#translate(host)}>
					${text('Translate')}
				</button>
			</div>
			<label
				>${text('Translation')}<textarea rows="4" readonly .value=${this.#result}></textarea>
			</label>`;
	}

	actions(host: ProofingPageHost) {
		return html`<button
			type="button"
			?disabled=${!this.#result || !this.source.replace}
			@click=${() => {
				this.#request.status = replaceSource(this.source, this.#result, host);
				host.refresh();
			}}
		>
			${host.text('Replace')}
		</button>`;
	}
}
