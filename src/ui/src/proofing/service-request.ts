import type { ProofingLabel } from './proofing-strings';
import type { ProofingPageHost } from './proofing-dialog';

export const CHANGED: ProofingLabel = 'The text has changed since, so nothing was replaced.';

/** The newest request of a page to a host's service: a later one replaces it, closing ends it. */
export class ServiceRequest {
	status: ProofingLabel | undefined;
	#current: AbortController | undefined;

	async run<T>(
		host: ProofingPageHost,
		busy: ProofingLabel,
		ask: (signal: AbortSignal) => Promise<T>,
		done: (answer: T) => ProofingLabel | undefined,
	): Promise<void> {
		this.#current?.abort();
		const current = (this.#current = new AbortController());
		const stop = () => current.abort();
		host.signal.addEventListener('abort', stop, { signal: current.signal });
		this.status = busy;
		host.refresh();
		let status: ProofingLabel | undefined;
		try {
			const answer = await ask(current.signal);
			if (current.signal.aborted) return;
			status = done(answer);
		} catch {
			if (current.signal.aborted) return;
			status = 'The service did not answer. Try again later.';
		}
		this.status = status;
		host.refresh();
	}
}

/** The most answers a list shows. */
const LIST_LIMIT = 100;

/** The words of a service's answer, which may be anything. */
export const wordList = (answer: unknown): string[] =>
	Array.isArray(answer)
		? answer.filter((word) => typeof word === 'string' && word.trim()).slice(0, LIST_LIMIT)
		: [];
