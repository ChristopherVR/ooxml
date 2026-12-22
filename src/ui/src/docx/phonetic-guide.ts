// Home > Phonetic Guide: the guides (`w:ruby`) of a selection as rows of base text and reading, and
// the one transaction that writes the rows back. Guides that already exist keep their own XML:
// only the reading and the properties the user changed are touched. Nothing here suggests a
// reading, since the editor has no dictionary.
import type { Mark, Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection, TextSelection, type EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	createRubyGuide,
	editRubyText,
	restyleRubyGuide,
	rubyBaseRuns,
	rubyDefaults,
	RUBY_MAX_POINTS,
	RUBY_MAX_TEXT,
	type RubyGuide,
	type RubyOptions,
	type TextRun,
} from 'ooxml-core/docx';
import { inlineNodeRun, runToInlineNodes } from 'ooxml-core/docx/ui';
import { keepBookmarks } from './bookmark-commands';
import { effectiveFont } from './font-sync';

/** Most rows one dialog edits. */
export const MAX_GUIDE_ROWS = 50;
/** Marks a new guide keeps from the text it replaces; formatting travels as the run's own. */
const CARRIED_MARKS = new Set(['insertion', 'comment', 'link', 'contentControl']);
const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
const CJK = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u30FC]/u;

export interface GuideUnit {
	kind: 'text' | 'ruby' | 'keep';
	from: number;
	to: number;
	node: ProseMirrorNode;
	base: string;
	/** The reading the guide has; empty for text without one. */
	reading: string;
	baseSizePt: number;
}

/** What the dialog shows: the properties common to the selection's guides, `null` where mixed. */
export interface GuideProperties {
	alignment: RubyGuide['alignment'] | null;
	offset: number | null;
	size: number | null;
	font: string | null;
}

export interface GuideSession {
	/** The document the positions below are in, and the paragraph that holds them. */
	doc: ProseMirrorNode;
	parent: ProseMirrorNode;
	start: number;
	from: number;
	to: number;
	units: GuideUnit[];
	rows: GuideUnit[];
	properties: GuideProperties | undefined;
	/** The size a guide of the first plain-text row would get by default, in points. */
	defaults: { offset: number; size: number };
}

export type GuideRead =
	| { session: GuideSession }
	| { error: 'select' | 'paragraphs' | 'tooMany' | 'empty' };

/**
 * The words of `text`, and each East Asian character with the marks and variation selectors on it:
 * a guide holds the whole of a character. One longer than a guide can be has no unit.
 */
function textUnits(text: string): { text: string; at: number }[] {
	const units: { text: string; at: number }[] = [];
	let word: { text: string; at: number; length: number } | undefined;
	for (const { segment, index } of graphemes.segment(text)) {
		const { length } = [...segment];
		const single = CJK.test(segment);
		if (/^\s/u.test(segment) || length > RUBY_MAX_TEXT) {
			word = undefined;
			continue;
		}
		if (word && !single && word.length + length <= RUBY_MAX_TEXT) {
			word.text += segment;
			word.length += length;
			continue;
		}
		const unit = { text: segment, at: index, length };
		units.push(unit);
		word = single ? undefined : unit;
	}
	return units;
}

const hasMark = (node: ProseMirrorNode, name: string) =>
	node.marks.some((mark) => mark.type.name === name);

/** The selection as units, or why there is nothing to edit. */
export function readGuides(state: EditorState): GuideRead {
	const { selection } = state;
	let from = selection.from;
	let to = selection.to;
	if (selection instanceof NodeSelection) {
		if (selection.node.type.name !== 'ruby') return { error: 'select' };
	} else if (!(selection instanceof TextSelection) || selection.empty) return { error: 'select' };
	const { $from, $to } = selection;
	if (!$from.sameParent($to) || !$from.parent.isTextblock) return { error: 'paragraphs' };
	const parent = $from.parent;
	const start = $from.start();
	from = Math.max(from, start);
	to = Math.min(to, $from.end());
	const units: GuideUnit[] = [];
	parent.forEach((child, offset) => {
		const childFrom = start + offset;
		const a = Math.max(childFrom, from);
		const b = Math.min(childFrom + child.nodeSize, to);
		if (b <= a) return;
		if (child.type.name === 'ruby') {
			const guide = child.attrs.guide as RubyGuide;
			units.push({
				kind: 'ruby',
				from: a,
				to: b,
				node: child,
				base: guide.base,
				reading: guide.annotation,
				baseSizePt: guide.baseSizePt ?? effectiveFont(state, child, parent, a).size,
			});
		} else if (child.isText && !hasMark(child, 'deletion') && !hasMark(child, 'field')) {
			const piece = child.cut(a - childFrom, b - childFrom);
			const size = effectiveFont(state, child, parent, a).size;
			let covered = 0;
			for (const unit of textUnits(piece.text!)) {
				if (unit.at > covered) units.push(keep(piece, a, covered, unit.at, size));
				units.push({
					kind: 'text',
					from: a + unit.at,
					to: a + unit.at + unit.text.length,
					node: piece.cut(unit.at, unit.at + unit.text.length),
					base: unit.text,
					reading: '',
					baseSizePt: size,
				});
				covered = unit.at + unit.text.length;
			}
			if (covered < piece.text!.length) units.push(keep(piece, a, covered, piece.text!.length, 0));
		} else
			units.push({
				kind: 'keep',
				from: a,
				to: b,
				node: child,
				base: '',
				reading: '',
				baseSizePt: 0,
			});
	});
	const rows = units.filter((unit) => unit.kind !== 'keep');
	if (rows.length > MAX_GUIDE_ROWS) return { error: 'tooMany' };
	if (!rows.length) return { error: 'empty' };
	const rubies = rows
		.filter((row) => row.kind === 'ruby')
		.map((row) => row.node.attrs.guide as RubyGuide);
	const same = <T>(values: T[]): T | null =>
		values.every((value) => value === values[0]) ? values[0]! : null;
	const { raisePt, sizePt } = rubyDefaults(
		(rows.find((row) => row.kind === 'text') ?? rows[0]!).baseSizePt,
	);
	return {
		session: {
			doc: state.doc,
			parent,
			start,
			from,
			to,
			units,
			rows,
			defaults: { offset: raisePt, size: sizePt },
			properties: rubies.length
				? {
						alignment: same(rubies.map((guide) => guide.alignment ?? 'center')),
						offset: same(rubies.map((guide) => guide.raisePt ?? guide.baseSizePt ?? 0)),
						size: same(rubies.map((guide) => guide.sizePt ?? 0)),
						font: same(rubies.map((guide) => guide.fontFamily ?? '')),
					}
				: undefined,
		},
	};
}

const keep = (
	piece: ProseMirrorNode,
	a: number,
	from: number,
	to: number,
	size: number,
): GuideUnit => ({
	kind: 'keep',
	from: a + from,
	to: a + to,
	node: piece.cut(from, to),
	base: '',
	reading: '',
	baseSizePt: size,
});

const blank = (reading: string) => reading.trim() === '';

/** The error of a reading the file cannot hold, or undefined. */
export function readingProblem(reading: string): 'reading' | undefined {
	return blank(reading) ||
		([...reading].length <= RUBY_MAX_TEXT && !/[\p{Cc}\u2028\u2029]/u.test(reading))
		? undefined
		: 'reading';
}

/** The numbers of the dialog are inside what the file format holds. */
export function optionsProblem(options: RubyOptions): 'numbers' | undefined {
	const bad = (value: number | undefined, min: number) =>
		value !== undefined && !(Number.isFinite(value) && value >= min && value <= RUBY_MAX_POINTS);
	return bad(options.sizePt, 1) || bad(options.raisePt, 0) ? 'numbers' : undefined;
}

const formatOf = (node: ProseMirrorNode): Partial<TextRun> => {
	const run = inlineNodeRun(node);
	if (!run) return {};
	const {
		text: _text,
		ruby: _ruby,
		revision: _revision,
		commentIds: _comments,
		link: _link,
		...format
	} = run;
	return format;
};

function guideNode(unit: GuideUnit, reading: string, options: RubyOptions, state: EditorState) {
	const format = formatOf(unit.node);
	const guide = createRubyGuide(
		unit.base,
		reading,
		// A document can hold text smaller than the least size a guide may state.
		{ ...options, baseSizePt: Math.min(Math.max(unit.baseSizePt, 1), RUBY_MAX_POINTS) },
		format,
	);
	const marks: Mark[] = unit.node.marks.filter((mark) => CARRIED_MARKS.has(mark.type.name));
	return state.schema.nodes.ruby!.create(
		{ guide, format: Object.keys(format).length ? JSON.stringify(format) : null },
		null,
		marks,
	);
}

/** A guide taken apart: its base text with the formatting of the guide and of each base run. */
function unwrapped(node: ProseMirrorNode, state: EditorState): ProseMirrorNode[] {
	const outer = inlineNodeRun(node);
	if (!outer) return [];
	const { text: _text, ruby, ...rest } = outer;
	return rubyBaseRuns(ruby!).flatMap((run) => runToInlineNodes({ ...rest, ...run }, state.schema));
}

/**
 * How far `[from, to)` of `before` has moved in `after`, or undefined when something inside it
 * changed. Positions are relative to the two nodes' content.
 */
function movedBy(
	before: ProseMirrorNode,
	after: ProseMirrorNode,
	from: number,
	to: number,
): number | undefined {
	const at = before.content.findDiffStart(after.content);
	const end = before.content.findDiffEnd(after.content);
	if (at === null || !end) return 0;
	const overlap = Math.max(0, at - Math.min(end.a, end.b));
	if (at >= to) return 0;
	return end.a + overlap <= from ? end.b - end.a : undefined;
}

/** The same, where the paragraph changed on both sides: the one place the text still stands. */
function foundAt(
	before: ProseMirrorNode,
	after: ProseMirrorNode,
	from: number,
	to: number,
): number | undefined {
	const text = before.slice(from, to).content;
	const places: number[] = [];
	for (let at = 0; at + to - from <= after.content.size && places.length < 2; at++)
		if (after.slice(at, at + to - from).content.eq(text)) places.push(at - from);
	return places.length === 1 ? places[0] : undefined;
}

/**
 * How far the session's text has moved in `doc`: another author may type while the dialog is open.
 * Undefined when the text itself changed or is gone, so the readings no longer belong to it.
 */
export function sessionShift(session: GuideSession, doc: ProseMirrorNode): number | undefined {
	const { parent, start, from, to } = session;
	if (doc.eq(session.doc)) return 0;
	const same: number[] = [];
	const named: { pos: number; node: ProseMirrorNode }[] = [];
	doc.descendants((node, pos) => {
		if (node === parent) same.push(pos + 1);
		if (node.type === parent.type && node.attrs.id && node.attrs.id === parent.attrs.id)
			named.push({ pos: pos + 1, node });
	});
	if (same.length === 1) return same[0]! - start;
	if (named.length !== 1) return movedBy(session.doc, doc, from, to);
	const range = [parent, named[0]!.node, from - start, to - start] as const;
	const inside = movedBy(...range) ?? foundAt(...range);
	return inside === undefined ? undefined : named[0]!.pos - start + inside;
}

/**
 * Writes `readings` (one per row, a blank one meaning no guide) and the `changed` properties in one
 * transaction. Returns what is wrong with the input, or undefined when it was applied (or nothing
 * changed).
 */
export function applyGuides(
	view: EditorView,
	session: GuideSession,
	readings: readonly string[],
	changed: RubyOptions,
): 'reading' | 'numbers' | 'moved' | undefined {
	if (!view.editable) return undefined;
	const problem = readings.map(readingProblem).find(Boolean) ?? optionsProblem(changed);
	if (problem) return problem;
	const { state } = view;
	const shift = sessionShift(session, state.doc);
	if (shift === undefined) return 'moved';
	const tr = state.tr;
	const edits: { from: number; to: number; nodes: ProseMirrorNode[] }[] = [];
	let row = 0;
	for (const unit of session.units) {
		if (unit.kind === 'keep') continue;
		const reading = readings[row++] ?? '';
		if (unit.kind === 'text') {
			if (!blank(reading))
				edits.push({
					from: unit.from,
					to: unit.to,
					nodes: [guideNode(unit, reading, changed, state)],
				});
			continue;
		}
		let guide = unit.node.attrs.guide as RubyGuide;
		if (blank(reading)) {
			edits.push({ from: unit.from, to: unit.to, nodes: unwrapped(unit.node, state) });
			continue;
		}
		const before = guide;
		if (reading !== guide.annotation) guide = editRubyText(guide, { annotation: reading });
		if (Object.keys(changed).length) guide = restyleRubyGuide(guide, changed);
		if (guide.sourceXml !== before.sourceXml)
			edits.push({
				from: unit.from,
				to: unit.to,
				nodes: [unit.node.type.create({ ...unit.node.attrs, guide }, null, unit.node.marks)],
			});
	}
	if (!edits.length) return undefined;
	for (const edit of edits.reverse())
		tr.replaceWith(edit.from + shift, edit.to + shift, edit.nodes);
	keepBookmarks(tr, session.from + shift);
	tr.setSelection(
		TextSelection.create(tr.doc, session.from + shift, tr.mapping.map(session.to + shift)),
	);
	view.dispatch(tr.scrollIntoView());
	return undefined;
}
