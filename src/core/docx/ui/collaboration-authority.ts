import type { Node as ProseMirrorNode, Schema } from 'prosemirror-model';
import { Step, Transform } from 'prosemirror-transform';
import { IdempotencyCache, classifyVersion } from '../../collab/ordering';
import { isValidId } from '../../collab/validation';
import { freezeBatch, parseBatch, type StepBatch } from './collaboration-protocol';

export interface CollaborationAuthorityConfig {
	sessionId: string;
	doc: ProseMirrorNode;
	version?: number;
	stepHistoryLimit?: number;
}

export type AuthorityResult =
	| { status: 'accepted' | 'duplicate'; batch: StepBatch }
	| { status: 'rejected'; reason: string };

const rejected = (reason: string): AuthorityResult => ({ status: 'rejected', reason });

type RecordStep = { version: number; clientId: string; step: Step };
const MAX_CACHED_REQUESTS = 5_000;

/** ProseMirror's own collab rebase uses this hook, but `prosemirror-transform` does not type it. */
interface MirroringMapping {
	setMirror(from: number, to: number): void;
}

/** Small in-memory reference authority. A host should replace it with its server and persistence. */
export class CollaborationAuthority {
	readonly sessionId: string;
	private readonly schema: Schema;
	private readonly stepHistoryLimit: number;
	private version: number;
	private documents = new Map<number, ProseMirrorNode>();
	private records: RecordStep[] = [];
	private readonly requests = new IdempotencyCache<StepBatch>(MAX_CACHED_REQUESTS);

	constructor(config: CollaborationAuthorityConfig) {
		if (!isValidId(config.sessionId)) throw new Error('Collaboration sessionId must be non-empty');
		const version = config.version ?? 0;
		if (!Number.isSafeInteger(version) || version < 0) throw new Error('Invalid starting version');
		this.sessionId = config.sessionId;
		this.schema = config.doc.type.schema;
		this.version = version;
		this.stepHistoryLimit = config.stepHistoryLimit ?? 2000;
		if (!Number.isSafeInteger(this.stepHistoryLimit) || this.stepHistoryLimit < 1)
			throw new Error('stepHistoryLimit must be positive');
		this.documents.set(version, config.doc);
	}

	get currentVersion(): number {
		return this.version;
	}

	get doc(): ProseMirrorNode {
		return this.documents.get(this.version)!;
	}

	submit(input: unknown): AuthorityResult {
		const parsed = parseBatch(input, this.schema);
		if (typeof parsed === 'string') return rejected(parsed);
		const { batch, steps, fingerprint } = parsed;
		if (batch.sessionId !== this.sessionId) return rejected('wrong-session');
		const prior = this.requests.check(batch.clientId, batch.batchId, fingerprint);
		if (prior.status === 'duplicate') return { status: 'duplicate', batch: prior.value };
		if (prior.status === 'reused') return rejected('batch-id-reused');
		if (classifyVersion(batch.version, this.version) === 'out-of-order')
			return rejected('out-of-order');
		const oldestVersion = this.records[0]?.version ?? this.version;
		if (batch.version < oldestVersion || !this.documents.has(batch.version))
			return rejected('stale');

		const baseDoc = this.documents.get(batch.version)!;
		const committed: Step[] = [];
		let transform: Transform;
		try {
			const local = new Transform(baseDoc);
			for (const step of steps) {
				const result = local.maybeStep(step);
				if (result.failed) return rejected(`step-failed: ${result.failed}`);
			}

			transform = new Transform(local.doc);
			for (let index = steps.length - 1; index >= 0; index--) {
				const result = transform.maybeStep(steps[index]!.invert(local.docs[index]!));
				if (result.failed) return rejected('could-not-rebase-local-steps');
			}
			for (const record of this.records.filter((item) => item.version >= batch.version)) {
				const result = transform.maybeStep(record.step);
				if (result.failed) return rejected('authority-history-invalid');
			}

			let mapFrom = steps.length;
			for (const step of steps) {
				const mapped = step.map(transform.mapping.slice(mapFrom));
				mapFrom--;
				// Its place is gone, as is the text typed in a row that somebody deleted meanwhile. The
				// author leaves the step out as well, once they receive what took the place away.
				if (!mapped || transform.maybeStep(mapped).failed) continue;
				(transform.mapping as unknown as MirroringMapping).setMirror(
					mapFrom,
					transform.steps.length - 1,
				);
				committed.push(mapped);
			}
			if (!committed.length) return rejected('rebase-conflict');
		} catch (cause) {
			return rejected(cause instanceof Error ? `invalid-step: ${cause.message}` : 'invalid-step');
		}

		const committedBatch = freezeBatch({
			protocol: 1,
			sessionId: this.sessionId,
			batchId: batch.batchId,
			version: this.version,
			clientId: batch.clientId,
			steps: committed.map((step) => step.toJSON()),
		});
		const committedStart = transform.steps.length - committed.length;
		for (const [index, step] of committed.entries()) {
			this.records.push({ version: this.version, clientId: batch.clientId, step });
			this.version++;
			// The last one has no document after it but the result.
			this.documents.set(this.version, transform.docs[committedStart + index + 1] ?? transform.doc);
		}
		this.requests.remember(batch.clientId, batch.batchId, fingerprint, committedBatch);
		this.pruneHistory();
		return { status: 'accepted', batch: committedBatch };
	}

	private pruneHistory() {
		while (this.records.length > this.stepHistoryLimit) {
			const removed = this.records.shift()!;
			for (const version of this.documents.keys())
				if (version <= removed.version) this.documents.delete(version);
		}
	}
}
