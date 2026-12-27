import { editPptNotesText, readPptSlideNotes } from '@christophervr/ole2/legacy-ppt-notes';
import { editPptShapeBounds } from '@christophervr/ole2/legacy-ppt-shape-edit';
import { readPptSlideShapes } from '@christophervr/ole2/legacy-ppt-shape-reader';
import { editPptSlideText, readPptSlideTexts } from '@christophervr/ole2/legacy-ppt-text';
import {
	editPptCharacterFontSize,
	readPptCharacterRuns,
} from '@christophervr/ole2/legacy-ppt-text-style';
import { parseOle2 } from '@christophervr/ole2/ole2-parser-read';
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

type SlideTarget = Pick<LegacyPptSlide, 'slideId' | 'persistId'>;

// The fixed-slot readers and editors of ole2, not its document class, which brings the editors of
// every kind of slide content, of charts and of the workbooks behind them.
function checkIntact(bytes: Uint8Array): void {
	const file = parseOle2(Uint8Array.from(bytes).buffer);
	if (file.warnings.length || isEncryptedLegacyPpt(file)) {
		throw new PptParseError(
			'Saving a binary copy requires an intact, unencrypted PowerPoint file.',
		);
	}
}

/** Notes that cannot be decoded are left out; the slides stay editable. */
function readNotes(bytes: Uint8Array): ReturnType<typeof readPptSlideNotes> {
	try {
		return readPptSlideNotes(bytes);
	} catch {
		return [];
	}
}

/** These identities refer to active binary records, independent of slide position and
 * the shape ids assigned by conversion. Never infer a text index from a shape index. */
export function inspectLegacyPpt(bytes: Uint8Array): LegacyPptSlide[] {
	checkIntact(bytes);
	const shapes = readPptSlideShapes(bytes);
	const notes = readNotes(bytes);
	return readPptSlideTexts(bytes).slides.map(({ slideId, persistId, texts }, index) => ({
		slideId,
		persistId,
		texts: texts.map(({ text }, textIndex) => ({ textIndex, text })),
		notes: (
			notes.find((note) => note.slideId === slideId && note.slidePersistId === persistId)?.texts ??
			[]
		).flatMap((note) =>
			note.role === 'body' && !note.editRefusal ? [{ shapeId: note.shapeId, text: note.text }] : [],
		),
		shapes: (shapes[index]?.shapes ?? []).flatMap((shape) => {
			const bounds = shape.anchor?.bounds;
			if (!bounds || shape.geometryRefusal) return [];
			const parentGroupId = shape.parentGroupId;
			return [
				{
					shapeId: shape.shapeId,
					bounds: { ...bounds },
					...(parentGroupId !== undefined ? { parentGroupId } : {}),
					...(shape.textReference === 'inline' ? { textIndexes: [...shape.textIndexes] } : {}),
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

const on =
	(target: SlideTarget) =>
	(slide: SlideTarget): boolean =>
		slide.slideId === target.slideId && slide.persistId === target.persistId;

/** The character runs of a text slot, whose record must be the only one of that identity. */
function readRuns(bytes: Uint8Array, target: SlideTarget & { textIndex: number }) {
	const slide = unique(readPptSlideTexts(bytes).slides, on(target));
	const atom = slide.texts[target.textIndex] ?? refuse();
	const record = unique(
		readPptCharacterRuns(bytes),
		(item) => on(target)(item) && item.headerOffset === atom.headerOffset,
	);
	return record.text === atom.text ? record : refuse();
}

/** Inspect only the selected text slot. Offsets of OLE records never leave the codec. */
export function inspectLegacyPptRuns(
	bytes: Uint8Array,
	target: SlideTarget & { textIndex: number },
): LegacyPptTextRuns {
	checkIntact(bytes);
	const { text, status, runs } = readRuns(bytes, target);
	return {
		text,
		status,
		runs: (status === 'decoded' ? runs : []).map(({ start, end, directFontSizePoints }) => ({
			start,
			end,
			...(directFontSizePoints === undefined ? {} : { directFontSizePoints }),
		})),
	};
}

type Edit<T extends LegacyPptEdit['type']> = Extract<LegacyPptEdit, { type: T }>;
type EditResult = ReturnType<typeof editPptSlideText>;

function editText(bytes: Uint8Array, edit: Edit<'text'>): EditResult {
	const { slides } = readPptSlideTexts(bytes);
	const slide = unique(slides, on(edit));
	const atom = slide.texts[edit.textIndex] ?? refuse();
	if (atom.text !== edit.original || !fitsLegacyText(edit.original, edit.text)) refuse();
	// Slides can show one record twice; an edit would then change a text nobody chose.
	if (edit.text !== atom.text)
		unique(
			slides.flatMap((item) => item.texts),
			(text) => text.headerOffset === atom.headerOffset,
		);
	return editPptSlideText(bytes, {
		slideIndex: slides.indexOf(slide),
		textIndex: edit.textIndex,
		expectedText: edit.original,
		text: edit.text,
	});
}

function editNotes(bytes: Uint8Array, edit: Edit<'notes'>): EditResult {
	unique(readPptSlideTexts(bytes).slides, on(edit));
	const notes = unique(
		readNotes(bytes),
		(item) => item.slideId === edit.slideId && item.slidePersistId === edit.persistId,
	);
	const note = unique(notes.texts, (item) => item.shapeId === edit.shapeId);
	if (note.role !== 'body' || note.editRefusal) refuse();
	if (note.text !== edit.original || !fitsLegacyText(edit.original, edit.text)) refuse();
	return editPptNotesText(bytes, {
		slideId: edit.slideId,
		slidePersistId: edit.persistId,
		notesId: notes.notesId,
		persistId: notes.persistId,
		shapeId: note.shapeId,
		expectedHeaderOffset: note.headerOffset,
		expectedText: note.text,
		text: edit.text,
	});
}

function editBounds(bytes: Uint8Array, edit: Edit<'bounds'>): EditResult {
	const slide = unique(readPptSlideShapes(bytes), on(edit));
	const shape = unique(slide.shapes, (item) => item.shapeId === edit.shapeId);
	const before = shape.anchor?.bounds;
	if (!before || shape.geometryRefusal) refuse();
	const { x, y, width, height } = edit.bounds;
	for (const key of ['x', 'y', 'width', 'height'] as const)
		if (before[key] !== edit.original[key] || !Number.isSafeInteger(edit.bounds[key])) refuse();
	return editPptShapeBounds(bytes, {
		slideId: edit.slideId,
		persistId: edit.persistId,
		shapeId: shape.shapeId,
		expectedHeaderOffset: shape.headerOffset,
		expectedBounds: before,
		bounds: { x, y, width, height },
	});
}

function editFontSize(bytes: Uint8Array, edit: Edit<'font-size'>): EditResult {
	const record = readRuns(bytes, edit);
	if (record.status !== 'decoded') refuse();
	const run = unique(record.runs, (item) => item.start === edit.start && item.end === edit.end);
	if (
		edit.end > record.text.length ||
		!Number.isInteger(edit.original) ||
		run.directFontSizePoints !== edit.original ||
		!Number.isInteger(edit.points) ||
		edit.points < 1 ||
		edit.points > 4000
	)
		refuse();
	return editPptCharacterFontSize(bytes, {
		slideId: edit.slideId,
		persistId: edit.persistId,
		headerOffset: record.headerOffset,
		runOffset: run.runOffset,
		styleHeaderOffset: run.styleHeaderOffset,
		start: run.start,
		end: run.end,
		expectedFontSizePoints: edit.original,
		fontSizePoints: edit.points,
	});
}

function applyEdit(bytes: Uint8Array, edit: LegacyPptEdit): Uint8Array {
	const result =
		edit.type === 'text'
			? editText(bytes, edit)
			: edit.type === 'notes'
				? editNotes(bytes, edit)
				: edit.type === 'bounds'
					? editBounds(bytes, edit)
					: edit.type === 'font-size'
						? editFontSize(bytes, edit)
						: refuse();
	if (result.status === 'unsupported') throw new PptParseError(result.reason);
	return result.bytes;
}

/** Stage the ordered edits in a private copy. Each expected value describes the
 * state after the previous edit. A refusal discards the entire copy. This path never
 * reconstructs opaque media, embedded objects or legacy VBA from a slide preview. */
export function editLegacyPptCopy(
	bytes: Uint8Array,
	edits: LegacyPptEdit | readonly LegacyPptEdit[],
): Uint8Array {
	checkIntact(bytes);
	const batch: readonly LegacyPptEdit[] = 'type' in edits ? [edits] : edits;
	const output = batch.reduce(applyEdit, Uint8Array.from(bytes));
	if (!batch.length) return output;
	checkIntact(output);
	preserveLegacyStorages(bytes, output, ['powerpoint document']);
	return output;
}
