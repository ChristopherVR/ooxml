/** The text of an inline editor for `ooxml-core/proofing`, and the way back to its DOM. */
import type { ProofingParagraph, ProofingStretch } from 'ooxml-core/proofing';
import type { PptxElement, TextPptxElement } from 'ooxml-core/pptx';
import { remapTextToSegments } from 'ooxml-core/pptx/editor/render/remap-text';
import type { InlineEditorTools } from './inline-proofing';

export interface InlineText extends InlineRuns {
	readonly paragraphs: readonly ProofingParagraph[];
	/** The DOM range of the characters `from` to `to`. */
	range(from: number, to: number): Range | undefined;
	/** The character at a DOM position. */
	offset(node: Node | null | undefined, offset: number): number | undefined;
}

type Run = Omit<ProofingStretch, 'at'>;

/** The runs last read, for when the selection is elsewhere (a menu has the focus). */
export interface InlineRuns {
	readonly text: string;
	readonly runs: readonly Run[];
}

/** The runs of the editor's text, with what Set Proofing Language says of each. */
function runsOf(
	{ currentBody, segmentsBodyText }: InlineEditorTools,
	editor: HTMLElement,
	element: PptxElement,
	text: string,
	before: InlineRuns | undefined,
): readonly Run[] {
	const draft = currentBody(editor, element)?.draft.textSegments;
	if (!draft && before?.text === text) return before.runs;
	const { textSegments, textStyle: base } = element as Pick<
		TextPptxElement,
		'textSegments' | 'textStyle'
	>;
	const segments = draft ?? remapTextToSegments(text, textSegments, base);
	// Text nobody can say of whether it is to be checked goes nowhere.
	if (segmentsBodyText(segments) !== text) return [{ text, skip: true }];
	return segments.map((segment) => ({
		text: segmentsBodyText([segment]),
		language: segment.style?.language ?? base?.language,
		skip:
			Boolean(segment.fieldType || segment.equationXml) ||
			(segment.style?.noProof ?? base?.noProof),
	}));
}

export function readInlineText(
	tools: InlineEditorTools,
	editor: HTMLElement,
	element: PptxElement,
	before?: InlineRuns,
): InlineText {
	const nodes: { node: Text; start: number }[] = [];
	const text = tools.readEditableText(editor, (node, start) => nodes.push({ node, start }));
	const paragraphs: { id: string; stretches: ProofingStretch[] }[] = [];
	let at = 0;
	const next = () => paragraphs.push({ id: `${element.id}:${paragraphs.length}`, stretches: [] });
	next();
	const runs = runsOf(tools, editor, element, text, before);
	for (const run of runs)
		for (const [index, part] of run.text.split('\n').entries()) {
			if (index > 0) {
				at++;
				next();
			}
			if (part) paragraphs.at(-1)!.stretches.push({ ...run, text: part, at });
			at += part.length;
		}
	const point = (index: number, end: boolean) => {
		const found = nodes.find(({ node, start }) =>
			end
				? start < index && index <= start + node.length
				: start <= index && index < start + node.length,
		);
		return found && { node: found.node, offset: index - found.start };
	};
	return {
		text,
		runs,
		paragraphs,
		range(from, to) {
			const start = point(from, false);
			const end = point(to, true);
			if (!start || !end) return undefined;
			const range = editor.ownerDocument.createRange();
			range.setStart(start.node, start.offset);
			range.setEnd(end.node, end.offset);
			return range;
		},
		offset(node, offset) {
			const found = nodes.find((one) => one.node === node);
			return found && found.start + offset;
		},
	};
}
