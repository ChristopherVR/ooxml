import { collab, getVersion, receiveTransaction, sendableSteps } from 'prosemirror-collab';
import { Plugin, type EditorState, type Transaction } from 'prosemirror-state';
import type { Step } from 'prosemirror-transform';
import { IdempotencyCache, classifyVersion } from '../../collab/ordering';
import { isValidId } from '../../collab/validation';
import {
	freezeBatch,
	parseBatch,
	type CollaborationConfig,
	type StepBatch,
} from './collaboration-protocol';
import { batchOf } from './batch-limits';
import { mergeReceivedLists } from './collaboration-merge';
import { stepsForOthers } from './list-step';
import { RECEIVED_STEPS_META } from './shared-anchors';
import { confirmLists, knowEarlierLists, type Origin, type SharedLists } from './shared-lists';
import { SHARED_DOCUMENT } from './shared-document';
import { PeerTableText } from './step-table-undo';
export type { CollaborationConfig, StepBatch } from './collaboration-protocol';
export { CollaborationAuthority } from './collaboration-authority';
export type { CollaborationAuthorityConfig, AuthorityResult } from './collaboration-authority';

export type ClientReceiveResult =
	| { status: 'applied'; transaction: Transaction }
	| {
			status: 'duplicate' | 'stale' | 'out-of-order' | 'wrong-session' | 'invalid';
			reason?: string;
	  };

const MAX_RECENT_BATCHES = 1_000;
const LISTS_META = 'docx-shared-lists';

/** Client-side plugin and transport helpers. It does not open a network connection. */
export class CollaborationClient {
	readonly plugin: Plugin;
	readonly sessionId: string;
	readonly clientId: string;
	private readonly joined: number;
	private sequence = 0;
	private pending?: StepBatch | undefined;
	/** How many steps of that batch still have a place in the document. */
	private left = 0;
	private readonly received = new IdempotencyCache(MAX_RECENT_BATCHES);
	private readonly tableText = new PeerTableText();

	constructor(config: CollaborationConfig) {
		if (!isValidId(config.sessionId) || !isValidId(config.clientId))
			throw new Error('Collaboration sessionId and clientId must be non-empty strings');
		const version = config.version ?? 0;
		if (!Number.isSafeInteger(version) || version < 0) throw new Error('Invalid starting version');
		this.sessionId = config.sessionId;
		this.clientId = config.clientId;
		this.joined = version;
		const { spec } = collab({ clientID: config.clientId, version });
		this.plugin = new Plugin({
			...spec,
			state: {
				...spec.state!,
				apply: (tr, value, old, state) => ({
					...spec.state!.apply.call(this.plugin, stepsForOthers(tr), value, old, state),
					lists: (tr.getMeta(LISTS_META) as SharedLists | undefined) ?? value.lists,
				}),
			},
			...SHARED_DOCUMENT,
			undoRemovesPeerTableText: (tr: Transaction) => this.tableText.removedBy(tr),
			appendTransaction: (transactions, _old, state) =>
				mergeReceivedLists(
					transactions,
					state,
					this.lists(state),
					sendableSteps(state)?.steps ?? [],
					this.origin(this.clientId, getVersion(state)),
				),
		});
	}

	private lists(state: EditorState): SharedLists {
		return (this.plugin.getState(state) as { lists?: SharedLists } | undefined)?.lists ?? {};
	}

	private origin(clientId: string, version: number): Origin {
		return { clientId, version, joined: this.joined };
	}

	get hasPendingAck(): boolean {
		return Boolean(this.pending);
	}

	pendingStepCount(state: EditorState): number {
		return sendableSteps(state)?.steps.length ?? 0;
	}

	/** Returns the same envelope until acknowledged, so transport retries are idempotent. */
	createPendingBatch(state: EditorState): StepBatch | null {
		if (this.pending) return this.pending;
		const sendable = sendableSteps(state);
		if (!sendable) return null;
		if (String(sendable.clientID) !== this.clientId)
			throw new Error('EditorState uses a different collaboration client ID');
		// Batch IDs are scoped by clientId in the protocol cache, so keep this
		// identifier bounded even when clientId itself uses the full 160 chars.
		const steps = batchOf(sendable.steps);
		this.pending = freezeBatch({
			protocol: 1,
			sessionId: this.sessionId,
			batchId: String(++this.sequence),
			version: sendable.version,
			clientId: this.clientId,
			steps,
		});
		this.left = steps.length;
		return this.pending;
	}

	/** Converts one ordered authority batch into the transaction hosts should dispatch. */
	receive(state: EditorState, input: unknown): ClientReceiveResult {
		const parsed = parseBatch(input, state.schema);
		if (typeof parsed === 'string') return { status: 'invalid', reason: parsed };
		const { batch, steps, fingerprint } = parsed;
		if (batch.sessionId !== this.sessionId) return { status: 'wrong-session' };
		const seen = this.received.check(batch.clientId, batch.batchId, fingerprint);
		if (seen.status === 'duplicate') return { status: 'duplicate' };
		if (seen.status === 'reused') return { status: 'invalid' };
		const order = classifyVersion(batch.version, collaborationVersion(state));
		if (order === 'stale' || order === 'out-of-order') return { status: order };
		let own: readonly Step[] | undefined;
		if (batch.clientId === this.clientId) {
			own = sendableSteps(state)?.steps.slice(0, steps.length) ?? [];
			// A server of an earlier version leaves out what a step says it is about.
			const text = (sent: readonly Step[]) =>
				JSON.stringify(
					sent.map((step) => ({
						...(step.toJSON() as object),
						own: undefined,
						from: undefined,
						knows: undefined,
					})),
				);
			if (this.pending?.batchId !== batch.batchId || text(own) !== text(steps))
				return { status: 'invalid', reason: 'Unexpected or mismatched acknowledgement' };
		}
		let transaction: Transaction;
		try {
			transaction = receiveTransaction(
				state,
				steps,
				steps.map(() => batch.clientId),
				{ mapSelectionBackward: true },
			).setMeta(RECEIVED_STEPS_META, steps.length);
			const start = (transaction.getMeta('rebased') as number | undefined) ?? 0;
			const origin = this.origin(batch.clientId, batch.version);
			const lists = own
				? confirmLists(this.lists(state), own, [], steps, origin)
				: confirmLists(this.lists(state), steps, transaction.docs.slice(start), undefined, origin);
			const after = batch.version + steps.length;
			knowEarlierLists(transaction, start + steps.length, lists, this.origin(this.clientId, after));
			transaction.setMeta(LISTS_META, lists);
			if (!own) this.tableText.received(transaction, start, steps.length);
		} catch (cause) {
			return {
				status: 'invalid',
				reason: cause instanceof Error ? cause.message : 'Could not apply collaboration steps',
			};
		}
		this.received.remember(batch.clientId, batch.batchId, fingerprint, undefined);
		if (own) this.left = 0;
		else if (this.pending) {
			// A step that was put back mirrors the one that took it off, the last of which was the first's.
			const rebased = transaction.getMeta('rebased') as number;
			const isBack = (_: Step, index: number) =>
				transaction.mapping.getMirror(rebased - 1 - index) !== undefined;
			this.left = sendableSteps(state)!.steps.slice(0, this.left).filter(isBack).length;
		}
		// The server has nothing to accept of a batch whose steps all lost their place.
		if (!this.left) this.pending = undefined;
		return { status: 'applied', transaction };
	}
}

function collaborationVersion(state: EditorState): number {
	try {
		return getVersion(state);
	} catch {
		throw new Error('EditorState is missing the collaboration plugin');
	}
}
