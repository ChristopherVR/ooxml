import {
	freshControlId,
	isContentControlLocked,
	type ContentControl,
	type ContentControlLock,
} from '../docx/content-control-model';
import { chainOf } from '../docx/content-controls/chains';
import { fieldResultSpans } from '../docx/field-result-spans';
import type { Block, Paragraph, TextRun } from '../docx/model';
import { loadDocx } from '../docx/parse';
import type { TableRowProperties } from '../docx/table-model';
import { docxBodyParagraphs } from './docx';
import { inField } from './docx-run-guards';

/** Headless Word content control authoring (wrap, unwrap, properties), shared by MCP and others. */

export type DocxNewControlKind =
	| 'richText'
	| 'text'
	| 'checkbox'
	| 'dropDownList'
	| 'comboBox'
	| 'date';

export interface DocxControlWrap {
	/**
	 * `inline` wraps runs of one paragraph, `block` whole body paragraphs, `row` the row of a body
	 * table holding the paragraph.
	 */
	level: 'inline' | 'block' | 'row';
	paragraphId: string;
	/** Inline: the first and last runs wrapped (inclusive); the last defaults to the first. */
	firstRunIndex?: number | undefined;
	lastRunIndex?: number | undefined;
	/** Block: the last paragraph wrapped (inclusive); by default only `paragraphId`. */
	lastParagraphId?: string | undefined;
	kind?: DocxNewControlKind | undefined;
	tag?: string | undefined;
	/** The title Word shows on the control's tab. */
	alias?: string | undefined;
	lock?: ContentControlLock | undefined;
	/** The wrapped text is the control's placeholder prompt, not a value (`w:showingPlcHdr`). */
	placeholder?: boolean | undefined;
	/** A list's entries; `value` defaults to `display`. */
	items?: { display: string; value?: string | undefined }[] | undefined;
	/** A date's picture, `M/d/yyyy` by default as in Word. */
	dateFormat?: string | undefined;
}

const listItems = (items: NonNullable<DocxControlWrap['items']>) =>
	items.map(({ display, value }) => ({ display, value: value ?? display }));

const BOXES = new Map([
	['☐', false],
	['☒', true],
]);

/** Controls that hold other controls in Word; a plain text, list, date or checkbox one does not. */
const HOLDS = new Set<ContentControl['kind']>(['richText', 'group']);

/**
 * Where a new control goes among the controls around runs or blocks `start` to `end` (inclusive):
 * inside the ones they all share, outermost first (a passage that is all of a control's content
 * goes inside it), around the others, which must lie wholly in the passage.
 */
function sharedControls(
	items: readonly Holder[],
	start: number,
	end: number,
	kind: ContentControl['kind'],
): ContentControl[] {
	const chains = items.map(chainOf);
	const inside = chains.slice(start, end + 1);
	let depth = 0;
	while (inside.every((chain) => chain[depth] && chain[depth]!.id === inside[0]![depth]!.id))
		depth++;
	const cut = [chains[start - 1], chains[end + 1]].some((chain) => {
		const edge = chain?.[depth];
		return edge && inside.some((other) => other[depth]?.id === edge.id);
	});
	if (cut) throw new Error('The passage cuts a content control: wrap all of it or none of it');
	const around = inside[0]!.slice(0, depth);
	refuseLockedContent(around);
	if (around.length && !HOLDS.has(around.at(-1)!.kind))
		throw new Error('Only a rich text or group control holds another control');
	if (inside.some((chain) => chain.length > depth) && kind !== 'richText')
		throw new Error('Only a rich text control holds other controls');
	return around;
}

/** A control whose content is locked takes no new control inside it, as no other edit goes there. */
function refuseLockedContent(controls: readonly ContentControl[]): void {
	if (controls.some((control) => isContentControlLocked(control, 'content')))
		throw new Error('The passage is in a content control whose content is locked');
}

/** Puts `control` in the chain of `holder` right after the `depth` controls it goes inside. */
function nest(holder: Holder, control: ContentControl, depth: number): void {
	const chain = chainOf(holder);
	const next = [...chain.slice(0, depth), control, ...chain.slice(depth)];
	holder.contentControl = next.at(-1)!;
	if (next.length > 1) holder.outerContentControls = next.slice(0, -1);
}

/** The paragraphs a block control wraps (consecutive body paragraphs) and the controls it goes in. */
function blockParagraphs(body: readonly Block[], wrap: DocxControlWrap) {
	const start = body.findIndex((block) => block.id === wrap.paragraphId);
	const end = body.findIndex((block) => block.id === (wrap.lastParagraphId ?? wrap.paragraphId));
	if (start < 0 || end < start)
		throw new Error('The paragraphs must be body paragraphs, the last one at or after the first');
	const range = body.slice(start, end + 1);
	if (!range.every((block): block is Paragraph => block.type === 'paragraph'))
		throw new Error('A block control wraps consecutive paragraphs, not tables');
	return { range, depth: sharedControls(body, start, end, 'richText').length };
}

/**
 * The row a row control wraps: the one of a body table holding the paragraph, not in a control
 * yet. Word reads a rich text control around several rows as that many tables, so it holds one.
 */
function tableRow(body: readonly Block[], paragraphId: string): TableRowProperties {
	for (const block of body) {
		if (block.type !== 'table') continue;
		const index = block.rows.findIndex((cells) =>
			cells.some((cell) => cell.paragraphs.some((paragraph) => paragraph.id === paragraphId)),
		);
		if (index < 0) continue;
		refuseLockedContent(chainOf(block));
		const properties = (block.rowProperties ??= []);
		block.rows.forEach((_, at) => (properties[at] ??= {}));
		const row = properties[index]!;
		if (row.contentControl) throw new Error('This row is already in a content control');
		return row;
	}
	throw new Error('The paragraph must be in a cell of a body table');
}

/**
 * Wraps runs of a paragraph (`inline`), consecutive body paragraphs (`block`) or a row of a body
 * table (`row`, as a list's repeated row is) in a new content control and returns its id. An
 * inline or block control nests inside the controls the whole passage is in and around those
 * wholly in it (`sharedControls`). An inline control holds a field only whole and in rich text,
 * and never a hyperlink or a tracked change; a block or row control is rich text.
 */
export async function wrapDocxContentControl(bytes: Uint8Array, wrap: DocxControlWrap) {
	const { level, kind = 'richText', items, dateFormat } = wrap;
	const loaded = await loadDocx(bytes);
	const { model } = loaded;
	if ((items !== undefined) !== (kind === 'dropDownList' || kind === 'comboBox'))
		throw new Error('A dropDownList or comboBox needs items, and only lists take them');
	if (dateFormat !== undefined && kind !== 'date')
		throw new Error('Only a date control takes a dateFormat');
	const used = new Set<string>();
	eachHolder(model.blocks, (holder) => {
		for (const control of chainOf(holder)) used.add(control.id);
	});
	const control: ContentControl = {
		id: freshControlId(used),
		level,
		kind,
		...(wrap.alias ? { alias: wrap.alias } : {}),
		...(wrap.tag ? { tag: wrap.tag } : {}),
		...(wrap.lock ? { lock: wrap.lock } : {}),
		...(wrap.placeholder ? { showingPlaceholder: true } : {}),
		...(items ? { items: listItems(items) } : {}),
		...(kind === 'date' ? { dateFormat: dateFormat ?? 'M/d/yyyy', dateLocale: 'en-US' } : {}),
	};
	if (level === 'block') {
		if (wrap.firstRunIndex !== undefined || wrap.lastRunIndex !== undefined)
			throw new Error('A block control wraps paragraphs: give lastParagraphId, not run indexes');
		if (kind !== 'richText') throw new Error('A block control is rich text');
		const { range, depth } = blockParagraphs(model.blocks, wrap);
		for (const paragraph of range) nest(paragraph, control, depth);
		return { bytes: await loaded.save(), id: control.id, warnings: model.warnings };
	}
	if (level === 'row') {
		if (
			wrap.firstRunIndex !== undefined ||
			wrap.lastRunIndex !== undefined ||
			wrap.lastParagraphId !== undefined
		)
			throw new Error('A row control wraps the one row holding paragraphId: give nothing else');
		if (kind !== 'richText') throw new Error('A row control is rich text');
		tableRow(model.blocks, wrap.paragraphId).contentControl = control;
		return { bytes: await loaded.save(), id: control.id, warnings: model.warnings };
	}
	if (wrap.lastParagraphId !== undefined)
		throw new Error('An inline control wraps runs of one paragraph: give run indexes');
	const paragraph = docxBodyParagraphs(model).find((item) => item.id === wrap.paragraphId);
	const first = wrap.firstRunIndex;
	const last = wrap.lastRunIndex ?? first;
	if (
		!paragraph ||
		first === undefined ||
		last === undefined ||
		last < first ||
		last >= paragraph.runs.length
	)
		throw new Error('Paragraph or runs do not exist');
	const runs = paragraph.runs.slice(first, last + 1);
	// Saving writes a hyperlink inside a run's controls, never a control inside a hyperlink.
	if (runs.some((run) => run.link)) throw new Error('The runs are in a hyperlink');
	if (runs.some((run) => run.revision || run.formField))
		throw new Error('An inline control cannot hold a tracked change or a legacy form field');
	if (!wholeFields(paragraph.runs, first, last))
		throw new Error(
			'An inline control holds whole fields only: wrap a field from its start to its end',
		);
	if (kind !== 'richText' && runs.some(inField))
		throw new Error('Only a rich text control holds a field');
	if (kind === 'checkbox') {
		const checked = BOXES.get(runs.map((run) => run.text).join(''));
		if (checked === undefined) throw new Error('A checkbox wraps a single ☐ or ☒ character');
		control.checked = checked;
	}
	const depth = sharedControls(paragraph.runs, first, last, kind).length;
	for (const run of runs) nest(run, control, depth);
	return { bytes: await loaded.save(), id: control.id, warnings: model.warnings };
}

/**
 * Whether runs `first` to `last` hold only whole fields: every field they touch, simple or complex
 * (its begin marker to its end), lies among them, and none of them is in a field that begins or
 * ends outside, in this paragraph or another.
 */
function wholeFields(runs: readonly TextRun[], first: number, last: number): boolean {
	const touched = fieldResultSpans(runs, { resultless: true }).filter(
		(span) => span.to >= first && span.from <= last,
	);
	if (touched.some((span) => span.from < first || span.to > last)) return false;
	return runs
		.slice(first, last + 1)
		.every(
			(run, at) =>
				!inField(run) || touched.some((span) => span.from <= first + at && first + at <= span.to),
		);
}

/** What carries a control in the model: a block, a table row or cell, or a run. */
interface Holder {
	contentControl?: ContentControl;
	outerContentControls?: ContentControl[];
}

/** Every holder of the body, tables, rows, cells and runs included. */
function eachHolder(blocks: readonly Block[], visit: (holder: Holder) => void): void {
	for (const block of blocks) {
		visit(block);
		if (block.type === 'paragraph') {
			for (const run of block.runs) visit(run);
			continue;
		}
		for (const row of block.rowProperties ?? []) visit(row);
		for (const row of block.rows)
			for (const cell of row) {
				visit(cell);
				eachHolder(cell.paragraphs, visit);
				if (cell.sourceBlocks) eachHolder(cell.sourceBlocks, visit);
			}
	}
}

/**
 * The body control `ref` names: `control:<id>` or `tag:<tag>` as `docx_list_form_fields` gives
 * them, or the bare id `docx_inspect` shows. A control saved without `w:id` has an id that the
 * next load does not repeat, so it is reached by its tag.
 */
function findControl(blocks: readonly Block[], ref: string): string {
	const all = new Map<string, ContentControl>();
	eachHolder(blocks, (holder) => {
		for (const control of chainOf(holder)) all.set(control.id, control);
	});
	if (ref.startsWith('tag:')) {
		const tagged = [...all.values()].filter((control) => control.tag === ref.slice(4));
		if (tagged.length !== 1)
			throw new Error(`${tagged.length ? 'Several controls have' : 'No control has'} this tag`);
		return tagged[0]!.id;
	}
	const id = ref.startsWith('control:') ? ref.slice('control:'.length) : ref;
	if (id.startsWith('sdt-gen-'))
		throw new Error('This control has no w:id: name it by its tag (tag:<tag>)');
	if (!all.has(id)) throw new Error('No content control of the body has this id');
	return id;
}

/**
 * Removes a content control and keeps what it holds where it was, with its formatting; the
 * controls around it and inside it stay.
 */
export async function unwrapDocxContentControl(bytes: Uint8Array, ref: string) {
	const loaded = await loadDocx(bytes);
	const { model } = loaded;
	const id = findControl(model.blocks, ref);
	eachHolder(model.blocks, (holder) => {
		const chain = chainOf(holder);
		if (!chain.some((control) => control.id === id)) return;
		const rest = chain.filter((control) => control.id !== id);
		// A holder that said which controls are around its own keeps saying it, so the writer
		// unwraps the one it lost (see `withChain` in content-controls/chains.ts).
		const tracks = holder.outerContentControls !== undefined || chain.length > 1;
		delete holder.contentControl;
		delete holder.outerContentControls;
		if (rest.length) holder.contentControl = rest.at(-1)!;
		if (tracks) holder.outerContentControls = rest.slice(0, -1);
	});
	return { bytes: await loaded.save(), id, warnings: model.warnings };
}

export interface DocxControlProperties {
	/** A new tag, or an empty string to remove it. */
	tag?: string | undefined;
	/** A new title, or an empty string to remove it. */
	alias?: string | undefined;
	/** A new lock, or `none` to unlock. */
	lock?: ContentControlLock | 'none' | undefined;
	/** A list's new entries (a dropDownList or comboBox only); `value` defaults to `display`. */
	items?: { display: string; value?: string | undefined }[] | undefined;
	/** A date's new picture (a date control only). */
	dateFormat?: string | undefined;
}

/** Changes the properties of a body content control (see `findControl` for `ref`). */
export async function setDocxContentControlProperties(
	bytes: Uint8Array,
	ref: string,
	properties: DocxControlProperties,
) {
	const loaded = await loadDocx(bytes);
	const { model } = loaded;
	const id = findControl(model.blocks, ref);
	const controls = new Set<ContentControl>();
	eachHolder(model.blocks, (holder) => {
		for (const control of chainOf(holder)) if (control.id === id) controls.add(control);
	});
	const { kind } = [...controls][0]!;
	const { tag, alias, lock, items, dateFormat } = properties;
	if (items !== undefined && kind !== 'dropDownList' && kind !== 'comboBox')
		throw new Error('Only a dropDownList or comboBox takes items');
	if (dateFormat !== undefined && kind !== 'date')
		throw new Error('Only a date control takes a dateFormat');
	const set = <K extends 'tag' | 'alias'>(control: ContentControl, key: K, value?: string) => {
		if (value === undefined) return;
		if (value) control[key] = value;
		else delete control[key];
	};
	for (const control of controls) {
		set(control, 'tag', tag);
		set(control, 'alias', alias);
		if (lock === 'none') delete control.lock;
		else if (lock) control.lock = lock;
		if (items) control.items = listItems(items);
		if (dateFormat !== undefined) control.dateFormat = dateFormat;
	}
	return { bytes: await loaded.save(), id, warnings: model.warnings };
}
