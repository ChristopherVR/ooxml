// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Word's Toggle Field Codes (Alt+F9 for every field, Shift+F9 for the selected ones) in the
// layout: a field showing its code draws `{ PAGE \* MERGEFORMAT }` in the formatting of its
// instruction and hides its result. Each run keeps its source length, so editor positions still
// map onto the document: the `begin` marker draws `{`, each instruction run its code and the
// `end` marker `}`; a simple field (`w:fldSimple`) draws `{ instr }` on its first result run.
import { documentParagraphs } from '../cell-blocks';
import type { DocumentModel, Paragraph } from '../model';
import type { LayoutBlock, LayoutDocumentInput, LayoutParagraph } from './input';
import { reviewSourceLength } from './review-display';

/** Which fields show their codes. */
export interface FieldCodeDisplay {
	/** Alt+F9: every field shows its code. */
	all?: boolean;
	/**
	 * Fields toggled one by one (Shift+F9), which show the opposite of `all`, by
	 * `fieldCodeKey`: their paragraph and the source offset of their start.
	 */
	toggled?: ReadonlySet<string>;
}

/** The key of the field starting at source `offset` of paragraph `paragraphId`. */
export const fieldCodeKey = (paragraphId: string, offset: number): string =>
	`${paragraphId}:${offset}`;

/** Whether `display` shows any field's code at all. */
export const showsFieldCodes = (display: FieldCodeDisplay | undefined): boolean =>
	Boolean(display && (display.all || display.toggled?.size));

/** What one stretch of source positions draws while codes show. */
interface Patch {
	from: number;
	to: number;
	text: string;
	fieldBegin?: true;
}

/** A complex field open while walking a paragraph. */
interface Frame {
	shown: boolean;
	inResult: boolean;
}

/** Whether nothing around the innermost frame hides it: no enclosing field shows its code there. */
const visible = (stack: readonly Frame[], below = stack.length): boolean =>
	stack.slice(0, below).every((frame) => !(frame.shown && frame.inResult));

/** The patches of one paragraph. A field that begins in an earlier paragraph is left as it is. */
function patches(paragraph: Paragraph, display: FieldCodeDisplay): Patch[] {
	if (!paragraph.runs.some((run) => run.field || run.fieldChar)) return [];
	const shown = (offset: number) =>
		Boolean(display.all) !== Boolean(display.toggled?.has(fieldCodeKey(paragraph.id, offset)));
	const found: Patch[] = [];
	const stack: Frame[] = [];
	let simple: { identity: string; start: number } | undefined;
	let offset = 0;
	for (const run of paragraph.runs) {
		const length = reviewSourceLength(run);
		const at = { from: offset, to: offset + length };
		offset += length;
		const top = stack.at(-1);
		if (run.fieldChar === 'begin') {
			const frame = { shown: shown(at.from), inResult: false };
			if (frame.shown && visible(stack)) found.push({ ...at, text: '{', fieldBegin: true });
			stack.push(frame);
		} else if (run.fieldCode !== undefined) {
			// An instruction run in a field's result is a nested field's result cached in code.
			if (top?.inResult) {
				if (!visible(stack)) found.push({ ...at, text: '' });
			} else if (top?.shown && visible(stack, stack.length - 1))
				found.push({ ...at, text: run.fieldCode.replace(/[\r\n]/g, ' ') });
		} else if (run.fieldChar === 'separate') {
			if (top) top.inResult = true;
		} else if (run.fieldChar === 'end') {
			stack.pop();
			if (top?.shown && visible(stack)) found.push({ ...at, text: '}' });
		} else if (run.field?.simple) {
			const identity = JSON.stringify([run.field.instr, run.fieldInstanceId ?? null]);
			if (simple?.identity !== identity) simple = { identity, start: at.from };
			if (!visible(stack)) found.push({ ...at, text: '' });
			else if (shown(simple.start))
				found.push({ ...at, text: simple.start === at.from ? `{ ${run.field.instr} }` : '' });
			continue;
		} else if (stack.length && !visible(stack)) found.push({ ...at, text: '' });
		simple = undefined;
	}
	return found;
}

function paragraphWithCodes(
	paragraph: LayoutParagraph,
	source: Paragraph | undefined,
	display: FieldCodeDisplay,
): LayoutParagraph {
	const list = source ? patches(source, display) : [];
	if (!list.length) return paragraph;
	let offset = 0;
	let changed = false;
	const runs = paragraph.runs.map((run) => {
		if (run.synthetic) return run;
		const from = offset;
		offset += run.sourceLength ?? run.text.length;
		const patch = list.find((item) => from >= item.from && from < item.to);
		// A display-only EQ paints its object on the opening marker itself.
		if (!patch || (run.object && !patch.fieldBegin)) return run;
		changed = true;
		const { hidden: _hidden, object: _object, ...shown } = run;
		return {
			...shown,
			text: from === patch.from ? patch.text : '',
			sourceLength: run.sourceLength ?? run.text.length,
		};
	});
	return changed ? { ...paragraph, runs } : paragraph;
}

/**
 * `input` with the fields `display` names drawing their codes instead of their results, in body
 * paragraphs and table cells. `model` is the one `input` was adapted from. The input itself when
 * no field shows its code.
 */
export function withFieldCodeRuns(
	input: LayoutDocumentInput,
	model: DocumentModel,
	display: FieldCodeDisplay | undefined,
): LayoutDocumentInput {
	if (!display || !showsFieldCodes(display)) return input;
	const paragraphs = new Map(documentParagraphs(model.blocks).map((item) => [item.id, item]));
	const block = (item: LayoutBlock): LayoutBlock => {
		if (item.kind === 'paragraph')
			return paragraphWithCodes(item, paragraphs.get(item.id), display);
		const rows = item.rows.map((row) => ({
			...row,
			cells: row.cells.map((cell) => ({
				...cell,
				paragraphs: cell.paragraphs.map((paragraph) => block(paragraph) as LayoutParagraph),
				...(cell.blocks ? { blocks: cell.blocks.map(block) } : {}),
			})),
		}));
		return { ...item, rows };
	};
	return {
		...input,
		sections: input.sections.map((section) => ({ ...section, blocks: section.blocks.map(block) })),
	};
}
