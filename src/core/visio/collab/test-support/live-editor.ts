import { editVsdx, type VisioEdit } from '../../index';
import { DocumentHistory } from '../../ui/document-history';
import { type DrawingLink, joinLinks } from '../drawing-link';
import { type LinkedMerger, createLinkedMerger, replayChanges } from '../index';

export const edit = async (bytes: Uint8Array, ...edits: readonly VisioEdit[]) =>
	(await editVsdx(bytes, [...edits])).bytes;

/** An editor of a live drawing and the file it has open, which others change as well. */
export class Editor {
	readonly history: DocumentHistory;
	/** What the editor's content is based on, as the storage session keeps it. */
	stored: Uint8Array;
	link: DrawingLink | undefined;
	constructor(bytes: Uint8Array) {
		this.stored = bytes;
		this.history = new DocumentHistory(bytes);
	}
	async edit(...edits: VisioEdit[]) {
		this.history.append(await edit(this.history.current.bytes, ...edits), []);
	}
	/**
	 * Combines the content with `remote`, as a storage session does, without showing it. `side`
	 * answers every question.
	 */
	async combine(remote: Uint8Array, side?: 'mine' | 'theirs'): Promise<Uint8Array> {
		this.#merger ??= await createLinkedMerger();
		const files = [this.stored, this.history.current.bytes, remote] as const;
		let merged = await this.#merger.merge(...files);
		if (merged.status !== 'merged' && side && merged.overlaps) {
			const choices = Object.fromEntries(merged.overlaps.map(({ id }) => [id, side]));
			merged = await this.#merger.merge(...files, { choices });
		}
		if (merged.status !== 'merged') throw new Error(merged.issues.join());
		return merged.bytes;
	}
	#merger: LinkedMerger | undefined;
	async receive(remote: Uint8Array, side?: 'mine' | 'theirs') {
		const bytes = await this.combine(remote, side);
		const { link } = await this.#merger!.compare(this.history.current.bytes, bytes);
		this.link = link;
		this.history.receive(bytes, link, this.history.state.dirty, joinLinks);
		this.stored = remote;
	}
	async step(kind: 'undo' | 'redo') {
		const plan = this.history.plan(kind)!;
		if (!plan.replay) return this.history.accept(plan);
		const { from, to, current, link } = plan.replay;
		const { bytes, carried } = await replayChanges(from, to, current, link);
		this.history.accept(plan, { bytes, link: carried.mine });
	}
}
