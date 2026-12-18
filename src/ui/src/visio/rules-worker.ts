/// <reference lib="webworker" />
import { checkVisioValidationRules, type VisioRuleResult } from 'ooxml-core/visio';

export type RulesWorkerResponse =
	| { type: 'results'; results: VisioRuleResult[] }
	| { type: 'error'; message: string };

if (typeof WorkerGlobalScope !== 'undefined' && self instanceof WorkerGlobalScope) {
	const worker = self as unknown as DedicatedWorkerGlobalScope;
	const answer = (response: RulesWorkerResponse) => worker.postMessage(response);
	worker.addEventListener('message', async (event: MessageEvent<Uint8Array>) => {
		if (event.origin && event.origin !== worker.location.origin) return;
		try {
			answer({ type: 'results', results: await checkVisioValidationRules(event.data) });
		} catch (cause) {
			const message = cause instanceof Error ? cause.message : String(cause);
			answer({ type: 'error', message: message.slice(0, 4096) });
		}
	});
}
