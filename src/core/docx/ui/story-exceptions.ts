// Headers, footers, footnotes and endnotes are kept whole in an attribute of the body's document.
// Under a protection that locks them, a new value may differ from the old one only inside the
// editable ranges of their paragraphs: this compares what is outside those.
import { cellSourceBlocks } from '../cell-blocks';
import type { PermissionRange } from '../form-field-model';
import { positionText } from '../inline-marker-positions';
import type { Block } from '../model';
import { NOTE_KINDS, parseNoteParts } from './note-data';
import { parseSectionParts } from './section-part-data';

type Allows = (range: PermissionRange) => boolean;

/** Stands for editable text; no character of a document. */
const OPEN = '\u0001';

/** The text of `blocks` that is locked, with a mark at each place that is not. */
function lockedText(blocks: readonly Block[], allows: Allows): string {
	let locked = '';
	/** The range that runs to the end of the paragraph before. */
	let open: string | undefined;
	for (const block of blocks) {
		if (block.type === 'table') {
			if (open !== undefined) locked += '\n';
			open = undefined;
			for (const row of block.rows)
				locked += `\u0002${row.map((cell) => `\u0003${lockedText(cellSourceBlocks(cell), allows)}`).join('')}`;
			continue;
		}
		const text = block.runs.map(positionText).join('');
		// A note's number is never edited, whatever range it is in.
		const first = block.runs[0]?.noteMark ? 1 : 0;
		const ranges = (Array.isArray(block.permissions) ? block.permissions : [])
			.filter(allows)
			.sort((x, y) => x.from - y.from);
		// The mark between two paragraphs of one range is as open as their text.
		const goesOn = open !== undefined && ranges[0]?.id === open && ranges[0].from <= first;
		if (open !== undefined && !goesOn) locked += '\n';
		open = undefined;
		let at = 0;
		for (const { id, from, to } of ranges) {
			locked += text.slice(at, Math.max(from, first));
			if (!locked.endsWith(OPEN)) locked += OPEN;
			at = Math.max(at, to, first);
			if (to >= text.length) open = id;
		}
		locked += text.slice(at);
		if (open === undefined) locked += '\n';
	}
	return open === undefined ? locked : `${locked}\n`;
}

/** The locked text of every header and footer, or of every note, by its place. */
function lockedStories(attr: string, value: unknown, allows: Allows): string {
	const stories: [place: string, blocks: Block[]][] = [];
	if (attr === 'noteParts') {
		const parts = parseNoteParts(value);
		for (const kind of NOTE_KINDS)
			for (const { id, blocks } of parts[kind] ?? []) stories.push([`${kind} ${id}`, blocks]);
	} else
		for (const [index, section] of (parseSectionParts(value) ?? []).entries())
			for (const kind of ['headers', 'footers'] as const)
				for (const [slot, part] of Object.entries(section[kind] ?? {}))
					if (part) stories.push([`${index} ${kind} ${slot} ${part.partName ?? ''}`, part.blocks]);
	return JSON.stringify(stories.map(([place, blocks]) => [place, lockedText(blocks, allows)]));
}

/** Whether `after` changes the stories of `before` only where `allows` says they may. */
export const storyChangeAllowed = (
	attr: string,
	before: unknown,
	after: unknown,
	allows: Allows,
): boolean => lockedStories(attr, before, allows) === lockedStories(attr, after, allows);

/** Whether a story has text that may be edited. */
export const hasEditableText = (blocks: readonly Block[], allows: Allows): boolean =>
	blocks.some((block) =>
		block.type === 'paragraph'
			? block.permissions?.some(allows)
			: block.rows.some((row) =>
					row.some((cell) => hasEditableText(cellSourceBlocks(cell), allows)),
				),
	);
