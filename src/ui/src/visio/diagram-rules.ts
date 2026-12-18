import type { VisioRuleResult } from 'ooxml-core/visio';
import { requestIsolated } from './isolated-request';
import type { RulesWorkerResponse } from './rules-worker';

/** Runs the rule sets a drawing carries, away from the page. Loaded with the first such check. */
export async function checkDrawingRules(source: Uint8Array): Promise<VisioRuleResult[]> {
	// Headless DOM consumers and hosts without Worker support still use the bounded check.
	if (typeof Worker === 'undefined') {
		const { checkVisioValidationRules } = await import('ooxml-core/visio');
		return checkVisioValidationRules(source);
	}
	const worker = new Worker(new URL('./rules-worker.js', import.meta.url), { type: 'module' });
	const answer = await requestIsolated<RulesWorkerResponse>(worker, source, {
		timeout: 'The check took too long and was stopped.',
		failed: 'The rules could not be checked.',
	});
	if (answer.type === 'error') throw new Error(answer.message);
	return answer.results;
}
