import {
	formulasOf,
	MAX_RANGE_CELLS,
	toWorkbookEdit,
	validateWorkbookEdit,
	workbookTitle,
} from './ai/workbook-edits.js';
import { toWordEdit, validateWordEdit, validateWordEditsTogether } from './ai/word-edits.js';

/** The engine loads on first use, so the chat can paint before any Office code arrives. */
const automation = () => import('ooxml-core/automation');
/** The PowerPoint and Excel functions, behind a chunk of their own (see ai-engines.js). */
const engines = () => import('./ai-engines.js');

export { inspect } from './ai/file-context.js';

/** Excel's address formatter. */
const addressFormatter = async () => (await engines()).addressFormatter();

/**
 * Checks every draft and the size of every edit, then throws when a proposed cell edit, defined name
 * or new workbook holds a formula the core refuses: one that can reach outside the workbook, calls an
 * AI service or refers to another workbook or a file,
 * wherever the function appears (`refusedFormula` in `ooxml-core/automation`). The core refuses
 * them again when the edit is applied or the file is built.
 */
export async function preflightActions({ changes = [], create = [] }) {
	if (!changes.length && !create.length) return;
	const { refusedFormula, validateDocumentDraft } = await automation();
	for (const item of create) validateDocumentDraft(item);
	const formulas = changes.flatMap((change) => formulasOf(change));
	const books = create.filter((item) => item.type === 'xlsx');
	if (!formulas.length && !books.length) return checkRanges(changes);
	const formatAddress = await addressFormatter();
	const check = (where, input, named) => {
		const why = refusedFormula(input, {}, named);
		if (why)
			throw new Error(
				`The proposed formula in ${where} was rejected because ${why}. Ask again without it.`,
			);
	};
	for (const { where, input, named } of formulas) check(where, input, named);
	for (const item of books)
		for (const sheet of item.sheets)
			(Array.isArray(sheet.rows) ? sheet.rows : []).forEach((row, r) =>
				(Array.isArray(row) ? row : []).forEach(
					(value, c) =>
						typeof value === 'string' &&
						check(`${sheet.name}!${formatAddress({ row: r, col: c })}`, value),
				),
			);
	await checkRanges(changes);
}

/** Every kind of edit a reply may propose, with the file type it is for. */
const CHANGE_KINDS = {
	word_run: 'docx',
	word_format: 'docx',
	word_insert: 'docx',
	word_delete: 'docx',
	cells: 'xlsx',
	workbook: 'xlsx',
	slide_run: 'pptx',
	shape_text: 'vsdx',
};
const TEXT_KEYS = { word_run: [], slide_run: ['elementId'], shape_text: ['pageId', 'shapeId'] };
const INDEX_KEYS = {
	cells: ['sheetIndex'],
	slide_run: ['slideIndex', 'runIndex'],
	word_run: ['runIndex'],
};

export function validateChanges(changes, docs) {
	if (!Array.isArray(changes) || changes.length > 30)
		throw new Error('The response has too many changes. Ask for a smaller edit.');
	for (const c of changes) {
		const doc = docs.find((d) => d.id === c?.documentId);
		if (!doc || doc.parent)
			throw new Error(
				'Edits must target selected top-level documents. Edit embedded files in their editor.',
			);
		if (!Object.hasOwn(CHANGE_KINDS, c.type) || CHANGE_KINDS[c.type] !== doc.kind)
			throw new Error('The proposed operation does not match the file type.');
		if (TEXT_KEYS[c.type] && (typeof c.text !== 'string' || c.text.length > 20000))
			throw new Error('Invalid replacement text.');
		for (const key of TEXT_KEYS[c.type] ?? [])
			if (typeof c[key] !== 'string' || c[key].length > 200)
				throw new Error('Invalid edit target.');
		for (const key of INDEX_KEYS[c.type] ?? [])
			if (!Number.isSafeInteger(c[key]) || c[key] < 0) throw new Error('Invalid edit index.');
		if (doc.kind === 'docx') validateWordEdit(c);
		if (c.type === 'workbook') validateWorkbookEdit(c);
		if (
			c.type === 'cells' &&
			(!Array.isArray(c.cells) ||
				c.cells.length > 500 ||
				c.cells.some(
					(cell) =>
						typeof cell?.address !== 'string' ||
						typeof cell.input !== 'string' ||
						cell.input.length > 20000,
				))
		)
			throw new Error('Invalid cell edits.');
	}
	validateWordEditsTogether(changes);
}

/** Throws when a workbook edit covers more cells than a person can review in one card. */
async function checkRanges(changes) {
	const ranged = changes.filter((c) => c.type === 'workbook' && c.range !== undefined);
	if (!ranged.length) return;
	const { rangeCells } = await engines();
	for (const change of ranged) {
		const cells = await rangeCells(change.range);
		if (!cells || cells > MAX_RANGE_CELLS)
			throw new Error(
				`${workbookTitle(change)}: an edit covers at most ${MAX_RANGE_CELLS.toLocaleString('en')} cells. Ask for a smaller range.`,
			);
	}
}

const changesOf = (changes, doc, kind) =>
	changes.filter((c) => c.documentId === doc.id && CHANGE_KINDS[c.type] === kind);

/**
 * Runs core edits made from `changes`. The core numbers a refused edit within the ones it was
 * given; the message names the edit instead, since some of a card's edits may have been left out.
 */
async function explained(changes, run) {
	try {
		return await run();
	} catch (error) {
		const [, number, why] = /^Edit (\d+): ([\s\S]+)$/u.exec(error?.message ?? '') ?? [];
		const change = changes[number - 1];
		if (!change)
			throw /^Track Changes is on/u.test(error?.message ?? '')
				? new Error(
						'Track Changes is on in this document. Use Review in document, then Close, to keep the edits as tracked changes.',
					)
				: error;
		throw new Error(change.type === 'workbook' ? `${workbookTitle(change)}: ${why}` : why, {
			cause: error,
		});
	}
}

/**
 * Document `doc` with its Word `changes` applied, all in one save: directly, or `asSuggestions`
 * as tracked changes by "Assistant".
 */
export async function editWord(changes, doc, { asSuggestions = false } = {}) {
	const own = changesOf(changes, doc, 'docx');
	const { applyDocxEdits } = await automation();
	const { bytes } = await explained(own, () =>
		applyDocxEdits(
			doc.bytes,
			own.map(toWordEdit),
			asSuggestions ? { track: { author: 'Assistant' } } : {},
		),
	);
	return bytes;
}

const shown = (value) =>
	value === null || value === undefined
		? '(empty)'
		: typeof value === 'object'
			? value.error
			: typeof value === 'boolean'
				? String(value).toUpperCase()
				: String(value);

/**
 * What the changes to spreadsheet `doc` would do, worked out by the core before anything is saved.
 * `steps` has one entry per change to it, in order: what the cells held, what goes and where it
 * ends up (`XlsxEditStep` in ooxml-core/automation). `effects` are the values that change beyond
 * the cells typed into (formulas that recalculate, spill ranges), at most `limit`, without the
 * cells that only moved; `more` counts the rest. `proposal` is what {@link prepareChanges} applies
 * when exactly these changes are approved.
 */
export async function reviewSpreadsheet(changes, doc, limit = 50) {
	const own = changesOf(changes, doc, 'xlsx');
	if (!own.length) return { effects: [], more: 0, steps: [] };
	await checkRanges(own);
	const { reviewXlsxEdits } = await automation();
	const { proposal, steps, effects, truncated } = await explained(own, () =>
		reviewXlsxEdits(doc.bytes, own.map(toWorkbookEdit)),
	);
	return {
		proposal,
		steps,
		effects: effects.slice(0, limit).map((effect) => ({
			where: effect.sheet,
			address: effect.address,
			before: shown(effect.before),
			after: shown(effect.after),
		})),
		more: Math.max(0, effects.length - limit) + (truncated ? 1 : 0),
	};
}

/**
 * The files with `changes` applied, as new revisions. Spreadsheet changes go through the core's
 * proposal: one reviewed for exactly these changes (`proposals`, by file id) is applied only to the
 * bytes it was reviewed against, so what is saved is what was shown; otherwise they are proposed
 * and applied in one step.
 */
export async function prepareChanges(changes, docs, proposals = {}) {
	const { editVisio, applyXlsxProposal } = await automation();
	validateChanges(changes, docs);
	const updates = new Map();
	const update = (original, bytes) =>
		updates.set(original.id, {
			...original,
			bytes,
			revision: original.revision + 1,
			modified: Date.now(),
		});
	for (const original of docs) {
		if (changesOf(changes, original, 'docx').length)
			update(original, await editWord(changes, original));
		const own = changesOf(changes, original, 'xlsx');
		if (!own.length) continue;
		const reviewed = proposals[original.id];
		const proposal =
			reviewed && JSON.stringify(reviewed.edits) === JSON.stringify(own.map(toWorkbookEdit))
				? reviewed
				: (await reviewSpreadsheet(own, original)).proposal;
		const { bytes, outputExtension } = await applyXlsxProposal(original.bytes, proposal);
		requireOriginalFormat(original, outputExtension);
		update(original, bytes);
	}
	for (const c of changes) {
		if (!['slide_run', 'shape_text'].includes(c.type)) continue;
		const original = docs.find((d) => d.id === c.documentId);
		const doc = updates.get(c.documentId) ?? original;
		const bytes =
			c.type === 'shape_text'
				? (
						await editVisio(doc.bytes, [
							{ type: 'replace-plain-text', pageId: c.pageId, shapeId: c.shapeId, text: c.text },
						])
					).bytes
				: await (
						await engines()
					).setPresentationRunText(doc.bytes, c.slideIndex, c.elementId, c.runIndex, c.text);
		update(original, bytes);
	}
	for (const doc of updates.values()) {
		if (doc.kind === 'xlsx') continue;
		const original = docs.find((item) => item.id === doc.id);
		const { preservedOfficeExtension } = await import('ooxml-core/opc/vba');
		const extension = await preservedOfficeExtension(original.bytes, doc.bytes);
		requireOriginalFormat(original, `.${extension}`);
	}
	return [...updates.values()];
}

function requireOriginalFormat(doc, extension) {
	if (doc.name && !doc.name.toLowerCase().endsWith(extension))
		throw new Error(`This edit requires a ${extension} copy. The original is unchanged.`);
}

/** The bytes of a new file the assistant proposed (see `validateCreate` in ai/protocol.js). */
export async function buildFile(item) {
	const {
		createDocxFromOutline,
		createXlsxFromSheets,
		createVisioFromSteps,
		validateDocumentDraft,
	} = await automation();
	validateDocumentDraft(item);
	if (item.type === 'docx') return createDocxFromOutline(item.blocks);
	if (item.type === 'xlsx') return createXlsxFromSheets(item.sheets, { preserveTypes: true });
	if (item.type === 'vsdx') return createVisioFromSteps(item.steps);
	const { createPresentationFromOutline } = await engines();
	return createPresentationFromOutline(item.slides, { title: item.name, theme: item.theme });
}
