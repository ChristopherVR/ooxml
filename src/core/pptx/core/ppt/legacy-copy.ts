import { PptDocument } from '@christophervr/ole2/ppt-document';
import { fitsLegacyText, preserveLegacyStorages } from '../../../vba/legacy-preservation';
import { isEncryptedLegacyPpt } from './ppt-to-pptx';
import { PptParseError } from './record-stream';

/** Local master units, eight per point. Only anchors the binary codec can edit are listed. */
export interface LegacyPptBounds {
	x: number;
	y: number;
	width: number;
	height: number;
}

export interface LegacyPptSlide {
	slideId: number;
	persistId: number;
	texts: { textIndex: number; text: string }[];
	notes: { shapeId: number; text: string }[];
	shapes: {
		shapeId: number;
		bounds: LegacyPptBounds;
		parentGroupId?: number;
		/** Only direct inline atoms have a resolved shape owner. */
		textIndexes?: number[];
	}[];
}

/** UTF-16 offsets within an active text atom, excluding the final paragraph mark.
 * Inherited sizes have no writable field and are deliberately absent. */
export interface LegacyPptRun {
	start: number;
	end: number;
	directFontSizePoints?: number;
}

export interface LegacyPptTextRuns {
	text: string;
	status: 'decoded' | 'absent' | 'unsupported';
	runs: LegacyPptRun[];
}

export type LegacyPptEdit = Pick<LegacyPptSlide, 'slideId' | 'persistId'> &
	(
		| { type: 'text'; textIndex: number; original: string; text: string }
		| { type: 'notes'; shapeId: number; original: string; text: string }
		| { type: 'bounds'; shapeId: number; original: LegacyPptBounds; bounds: LegacyPptBounds }
		| {
				type: 'font-size';
				textIndex: number;
				start: number;
				end: number;
				original: number;
				points: number;
		  }
	);

function open(bytes: Uint8Array): PptDocument {
	const document = new PptDocument(bytes);
	if (document.warnings.length || isEncryptedLegacyPpt(document)) {
		throw new PptParseError(
			'Saving a binary copy requires an intact, unencrypted PowerPoint file.',
		);
	}
	return document;
}

/** These identities refer to active binary records, independent of slide position and
 * the shape ids assigned by conversion. Never infer a text index from a shape index. */
export function inspectLegacyPpt(bytes: Uint8Array): LegacyPptSlide[] {
	return open(bytes).slides.map((slide) => ({
		slideId: slide.slideId,
		persistId: slide.persistId,
		texts: slide.texts.map(({ textIndex, text }) => ({ textIndex, text })),
		notes: (slide.notes?.texts ?? []).flatMap((note) =>
			note.role === 'body' && !note.editRefusal ? [{ shapeId: note.shapeId, text: note.text }] : [],
		),
		shapes: slide.shapes.flatMap((shape) => {
			const bounds = shape.bounds;
			if (!bounds || shape.geometryRefusal) return [];
			const parentGroupId = shape.parentGroupId;
			return [
				{
					shapeId: shape.shapeId,
					bounds: { ...bounds },
					...(parentGroupId !== undefined ? { parentGroupId } : {}),
					...(shape.textReference === 'inline'
						? { textIndexes: shape.texts.map((slot) => slot.textIndex) }
						: {}),
				},
			];
		}),
	}));
}

function refuse(): never {
	throw new PptParseError('The original PowerPoint record changed or cannot preserve this edit.');
}

function unique<T>(items: readonly T[], matches: (item: T) => boolean): T {
	const found = items.filter(matches);
	return found.length === 1 ? found[0]! : refuse();
}

/** Inspect only the selected text slot. Offsets of OLE records never leave the codec. */
export function inspectLegacyPptRuns(
	bytes: Uint8Array,
	target: Pick<LegacyPptSlide, 'slideId' | 'persistId'> & { textIndex: number },
): LegacyPptTextRuns {
	const slide = unique(
		open(bytes).slides,
		(item) => item.slideId === target.slideId && item.persistId === target.persistId,
	);
	const slot = unique(slide.texts, (item) => item.textIndex === target.textIndex);
	const status = slot.runsStatus;
	const runs =
		status === 'decoded'
			? slot.runs.map((run) => {
					const { start, end, directFontSizePoints } = run;
					return {
						start,
						end,
						...(directFontSizePoints === undefined ? {} : { directFontSizePoints }),
					};
				})
			: [];
	return { text: slot.text, status, runs };
}

function replaceText(slot: { text: string }, edit: { original: string; text: string }): void {
	if (slot.text !== edit.original || !fitsLegacyText(edit.original, edit.text)) refuse();
	slot.text = edit.text;
}

function applyEdit(document: PptDocument, edit: LegacyPptEdit): void {
	const slide = unique(
		document.slides,
		(s) => s.slideId === edit.slideId && s.persistId === edit.persistId,
	);
	if (edit.type === 'bounds') {
		const shape = unique(slide.shapes, (s) => s.shapeId === edit.shapeId);
		const before = shape.bounds;
		if (!before || shape.geometryRefusal) refuse();
		const { x, y, width, height } = edit.bounds;
		for (const key of ['x', 'y', 'width', 'height'] as const) {
			if (before[key] !== edit.original[key] || !Number.isSafeInteger(edit.bounds[key])) refuse();
		}
		shape.bounds = { x, y, width, height };
	} else if (edit.type === 'notes') {
		const note = unique(slide.notes?.texts ?? [], (n) => n.shapeId === edit.shapeId);
		if (note.role !== 'body' || note.editRefusal) refuse();
		replaceText(note, edit);
	} else {
		const slot = unique(slide.texts, (t) => t.textIndex === edit.textIndex);
		if (edit.type === 'text') replaceText(slot, edit);
		else if (edit.type === 'font-size') {
			if (
				slot.runsStatus !== 'decoded' ||
				edit.start < 0 ||
				edit.end <= edit.start ||
				edit.end > slot.text.length
			)
				refuse();
			const run = unique(slot.runs, (r) => r.start === edit.start && r.end === edit.end);
			if (
				!Number.isInteger(edit.original) ||
				run.directFontSizePoints !== edit.original ||
				!Number.isInteger(edit.points) ||
				edit.points < 1 ||
				edit.points > 4000
			)
				refuse();
			run.directFontSizePoints = edit.points;
		} else refuse();
	}
}

/** Stage the ordered edits in a private document. Each expected value describes the
 * state after the previous edit. A refusal discards the entire copy. This path never
 * reconstructs opaque media, embedded objects or legacy VBA from a slide preview. */
export function editLegacyPptCopy(
	bytes: Uint8Array,
	edits: LegacyPptEdit | readonly LegacyPptEdit[],
): Uint8Array {
	const document = open(Uint8Array.from(bytes));
	const batch: readonly LegacyPptEdit[] = 'type' in edits ? [edits] : edits;
	for (const edit of batch) applyEdit(document, edit);
	if (!batch.length) return Uint8Array.from(bytes);
	const output = document.serialize();
	preserveLegacyStorages(bytes, output, ['powerpoint document']);
	return output;
}
