import { Presentation } from './api/presentation';
import { PowerPointApiError } from './errors';
import type { ObjectModelLimits } from './limits';
import { rootObject } from './runtime/client-object';
import type { ClientContext } from './runtime/object-types';
import { RequestQueue, type QueuedCall } from './runtime/request-queue';
import { strictObject } from './runtime/strict-object';

/** What a batch function gets: the presentation, and `sync` to run what is queued. */
export interface RequestContext {
	readonly presentation: Presentation;
	/**
	 * Runs the queued calls in order, as one change that can be undone. When one fails, none of them
	 * has any effect and the error names it. Loaded values can be read afterwards.
	 */
	sync<T>(passThrough?: T): Promise<T>;
}

export function createRequestContext(
	limits: ObjectModelLimits,
	apply: (calls: readonly QueuedCall[]) => Promise<void>,
): RequestContext {
	const queue = new RequestQueue(limits);
	let syncs = 0;
	const client: ClientContext = { queue, facade: () => context };
	const context: RequestContext = strictObject('context', {
		presentation: rootObject(client, Presentation, 'presentation'),
		sync: async <T>(passThrough?: T): Promise<T> => {
			const calls = queue.take();
			if (++syncs > limits.syncs)
				throw new PowerPointApiError(
					'LimitExceeded',
					`One run may sync ${limits.syncs} times`,
					'context.sync()',
				);
			if (calls.length > 0) await apply(calls);
			return passThrough as T;
		},
	});
	return context;
}
