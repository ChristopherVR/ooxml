import type { Schema } from 'prosemirror-model';
import { Step } from 'prosemirror-transform';
import { freezeDeep } from '../../collab/ordering';
import { isValidId } from '../../collab/validation';
import { MAX_LENGTH, MAX_STEPS } from './batch-limits';
import { receivedStep } from './list-step';

export interface CollaborationConfig {
	sessionId: string;
	clientId: string;
	version?: number;
}

/** Version is the authority version immediately before applying these steps. */
export interface StepBatch {
	protocol: 1;
	sessionId: string;
	batchId: string;
	version: number;
	clientId: string;
	steps: readonly unknown[];
}

export type ParsedBatch = { batch: StepBatch; steps: Step[]; fingerprint: string };

/** Freezing comes from the shared collab area. */
export const freezeBatch = (batch: StepBatch): StepBatch => freezeDeep(batch);

export function parseBatch(value: unknown, schema: Schema): ParsedBatch | string {
	if (!value || typeof value !== 'object' || Array.isArray(value)) return 'Batch must be an object';
	const { protocol, sessionId, batchId, version, clientId, steps } = value as Record<
		string,
		unknown
	>;
	if (protocol !== 1) return 'Unsupported collaboration protocol';
	if (!isValidId(sessionId) || !isValidId(batchId) || !isValidId(clientId))
		return 'Session, batch, and client IDs must be non-empty strings';
	if (!Number.isSafeInteger(version) || Number(version) < 0)
		return 'Version must be a non-negative safe integer';
	if (!Array.isArray(steps) || steps.length < 1 || steps.length > MAX_STEPS)
		return 'Batch must contain between 1 and 500 steps';
	try {
		if (JSON.stringify(steps).length > MAX_LENGTH) return 'Step batch exceeds the 1 MB limit';
		const batch: StepBatch = {
			protocol,
			sessionId,
			batchId,
			version: Number(version),
			clientId,
			steps,
		};
		return {
			batch,
			steps: steps.map((step) => receivedStep(Step.fromJSON(schema, step), step)),
			fingerprint: JSON.stringify(batch),
		};
	} catch (cause) {
		return cause instanceof Error ? `Invalid step JSON: ${cause.message}` : 'Invalid step JSON';
	}
}
