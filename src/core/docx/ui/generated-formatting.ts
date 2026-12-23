// Formatting the editor gives what it generates (the font of a check box's glyph, the tab stops of
// a table of contents), which "Limit formatting to a selection of styles" does not take for the
// user's. The code that generates the content names the very nodes here, beside the transaction:
// nothing in a document, in pasted content or in a transaction's metadata says it.
import { Fragment, Mark, type Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import { paragraphFormatting } from './formatting-restriction';
import { jsonOf } from './json-values';

interface Generated {
	/** The marks of the generated text, by the text. */
	texts: Map<string, (readonly Mark[])[]>;
	/** The text and formatting of the generated paragraphs. */
	paragraphs: Set<string>;
}
const generatedBy = new WeakMap<Transaction, Generated>();

const paragraphKey = (node: Node) => jsonOf([node.textContent, paragraphFormatting(node)]) ?? '';

/**
 * Says that `tr` inserts `content` as the editor generated it, so that its formatting is not judged
 * as the user's. Only for content whose formatting the generating code itself chooses.
 */
export function markGenerated(
	tr: Transaction,
	content: Fragment | Node | readonly Node[],
): Transaction {
	const made: Generated = generatedBy.get(tr) ?? { texts: new Map(), paragraphs: new Set() };
	generatedBy.set(tr, made);
	const add = (node: Node) => {
		if (node.isText) {
			const marks = made.texts.get(node.text!) ?? [];
			made.texts.set(node.text!, [...marks, node.marks]);
		} else if (node.type.name === 'paragraph') made.paragraphs.add(paragraphKey(node));
	};
	Fragment.from(content).descendants(add);
	return tr;
}

/** Says of `to`, which takes over the steps of `from`, what was said of that. */
export function carryGenerated(from: Transaction, to: Transaction): void {
	const [source, target] = [generatedBy.get(from), generatedBy.get(to)];
	if (!source) return;
	const texts = new Map(target?.texts);
	for (const [text, marks] of source.texts) texts.set(text, [...(texts.get(text) ?? []), ...marks]);
	generatedBy.set(to, {
		texts,
		paragraphs: new Set([...(target?.paragraphs ?? []), ...source.paragraphs]),
	});
}

/** Whether text or a paragraph is, as it stands, what `tr` was said to generate. */
export function generatedIn(tr: Transaction) {
	const made = generatedBy.get(tr);
	return (
		made && {
			text: (run: { text: string; marks: readonly Mark[] }): boolean =>
				Boolean(made.texts.get(run.text)?.some((marks) => Mark.sameSet(marks, run.marks))),
			paragraph: (node: Node): boolean => made.paragraphs.has(paragraphKey(node)),
		}
	);
}
