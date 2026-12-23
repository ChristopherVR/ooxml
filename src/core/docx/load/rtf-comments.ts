import { decodeDttm } from '@christophervr/ole2/doc-notes';
import type { Comment, DocumentModel, TextRun } from '../model';
import { groupText, subgroups } from './rtf-format';
import { control, destination, type RtfGroup } from './rtf-syntax';

/** Word writes both numeric control parameters and space-delimited numbers. */
function number(group: RtfGroup, word: string): number | undefined {
	const parameter = control(group, word);
	const raw = parameter === undefined ? groupText(group).trim() : String(parameter);
	if (!/^-?\d{1,10}$/.test(raw)) return;
	const value = Number(raw);
	if (value >= -0x80000000 && value <= 0xffffffff) return value;
}

function timestamp(group: RtfGroup): string | undefined {
	const year = control(group, 'yr');
	const month = control(group, 'mo');
	const day = control(group, 'dy');
	const hour = control(group, 'hr') ?? 0;
	const minute = control(group, 'min') ?? 0;
	const second = control(group, 'sec') ?? 0;
	if (!year || !month || !day || year < 1000 || year > 9999) return;
	const date = new Date(Date.UTC(year, month - 1, day, hour, minute, second));
	if (
		date.getUTCFullYear() !== year ||
		date.getUTCMonth() !== month - 1 ||
		date.getUTCDate() !== day ||
		date.getUTCHours() !== hour ||
		date.getUTCMinutes() !== minute ||
		date.getUTCSeconds() !== second
	)
		return;
	return date.toISOString().slice(0, 19);
}

interface Span {
	start: number;
	end?: number;
}

/** Markers may cross formatting groups, paragraphs and tables. Bind at the end
 * of the main story so a definition need not follow its closing marker. */
export class RtfComments {
	private readonly runs: TextRun[] = [];
	private readonly spans = new Map<number, Span | null>();
	private readonly pending: { id: string; ref: number; anchor: TextRun }[] = [];
	private initials = '';
	private author = '';
	private date: string | undefined;

	constructor(private readonly model: DocumentModel) {}

	track(run: TextRun): void {
		if (this.spans.size) this.runs.push(run);
	}

	group(dest: string, group: RtfGroup, read: () => string, runs: TextRun[]): void {
		if (dest === 'atrfstart' || dest === 'atrfend') {
			const id = number(group, dest);
			if (id === undefined) return;
			const span = this.spans.get(id);
			if (dest === 'atrfstart' && span === undefined)
				this.spans.set(id, { start: this.runs.length });
			else if (dest === 'atrfend' && span && span.end === undefined) span.end = this.runs.length;
			else this.spans.set(id, null);
		} else if (dest === 'atnid') {
			this.initials = read().trim();
		} else if (dest === 'atnauthor') {
			this.author = read().trim();
		} else if (dest === 'atntime') {
			this.date = timestamp(group);
		} else if (dest === 'annotation') {
			const comments = (this.model.comments ??= []);
			const id = String(comments.length);
			let ref: number | undefined;
			let date = this.date;
			let parentId: string | undefined;
			for (const part of subgroups(group)) {
				const name = destination(part);
				if (name === 'atnref') ref = number(part, name);
				if (name === 'atndate') date ??= decodeDttm(number(part, name) ?? 0);
				if (name === 'atnparent') parentId = this.parent(comments, number(part, name));
			}
			comments.push({
				id,
				author: this.author || this.initials || 'Unknown',
				text: read(),
				...(this.initials && { initials: this.initials }),
				...(date && { date }),
				...(parentId && { parentId }),
			});
			this.initials = this.author = '';
			this.date = undefined;
			const anchor: TextRun = { text: '' };
			runs.push(anchor);
			if (ref === undefined) anchor.commentIds = [id];
			else this.pending.push({ id, ref, anchor });
		}
	}

	/**
	 * The comment a reply belongs to. The files Word writes count back from the reply (-1 is the
	 * comment just before it), as `diatrdParent` does in its binary format; a reply to a reply is
	 * one more in the same thread.
	 */
	private parent(comments: readonly Comment[], offset: number | undefined): string | undefined {
		const comment = offset !== undefined && offset < 0 && comments[comments.length + offset];
		if (comment) return comment.parentId ?? comment.id;
		this.model.warnings.push(
			'An RTF comment reply whose comment was not found is imported as a separate comment.',
		);
		return undefined;
	}

	finish(): void {
		let remaining = 1_000_000;
		let missed = false;
		for (const { id, ref, anchor } of this.pending) {
			const span = this.spans.get(ref);
			if (
				!span ||
				span.end === undefined ||
				span.end <= span.start ||
				span.end - span.start > remaining
			) {
				anchor.commentIds = [id];
				missed = true;
				continue;
			}
			remaining -= span.end - span.start;
			for (let i = span.start; i < span.end; i++) (this.runs[i]!.commentIds ??= []).push(id);
		}
		if (missed)
			this.model.warnings.push(
				'Some RTF comment ranges were unclear. Those comments are anchored at their reference marks.',
			);
	}
}

export const COMMENT_GROUPS = new Set([
	'atrfstart',
	'atrfend',
	'atnid',
	'atnauthor',
	'atntime',
	'atnref',
	'atndate',
	'atnparent',
	'atnicn',
	'annotation',
]);
