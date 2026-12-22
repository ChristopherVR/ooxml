// Writes the formatting of a comment's text (`Comment.displayRuns`) into its paragraphs. Only runs
// that look different from it change; their other properties and the links around them stay.
import { commentRunFormat } from './comment-text-runs';
import { commentRunsText, sameCommentFormat, sliceCommentRuns } from './comment-runs';
import type { CommentDisplayRun, TextRun } from './model';
import { paragraphText, paragraphTextNodes } from './paragraph-text';
import { parseDirectRunProperties } from './run-properties';
import { runContentText } from './special-characters';
import { setRunProperties } from './write-run';
import { elements, first, named, WORD_NS, type XmlElement } from './xml';

const UNDERLINE = { double: 'double', dotted: 'dotted', dashed: 'dash', wavy: 'wave' } as const;

function setFormat(run: XmlElement, format: CommentDisplayRun): void {
	const base: TextRun = { text: '', ...parseDirectRunProperties(first(run, 'rPr')) };
	const now = commentRunFormat(run);
	const next = { ...base };
	const toggle = (
		on: boolean | undefined,
		...keys: ('bold' | 'boldComplexScript' | 'italic' | 'italicComplexScript' | 'strike')[]
	) => {
		for (const key of keys)
			if (on) next[key] = true;
			else delete next[key];
	};
	// Right-to-left and complex text has properties of its own for these two.
	if (Boolean(now.bold) !== Boolean(format.bold)) toggle(format.bold, 'bold', 'boldComplexScript');
	if (Boolean(now.italic) !== Boolean(format.italic))
		toggle(format.italic, 'italic', 'italicComplexScript');
	if (Boolean(now.strike) !== Boolean(format.strike)) {
		toggle(format.strike, 'strike');
		delete next.doubleStrike;
	}
	if (
		Boolean(now.underline) !== Boolean(format.underline) ||
		now.underlineStyle !== format.underlineStyle
	) {
		delete next.underlineStyle;
		if (format.underline) {
			next.underline = true;
			if (format.underlineStyle) next.underlineStyle = UNDERLINE[format.underlineStyle];
		} else {
			delete next.underline;
			delete next.underlineColor;
			delete next.underlineColorTheme;
		}
	}
	if (now.verticalAlign !== format.verticalAlign) {
		if (format.verticalAlign) next.verticalAlign = format.verticalAlign;
		else delete next.verticalAlign;
	}
	setRunProperties(run.ownerDocument!, run, next, base, false);
}

/** The text leaves of one run with the formatted text each is to hold. */
type Leaves = Map<XmlElement, CommentDisplayRun[]>;

/** Splits `run` where the formatting of its text changes. */
function formatRun(run: XmlElement, leaves: Leaves): void {
	const now = commentRunFormat(run);
	if ([...leaves.values()].flat().every((part) => sameCommentFormat(part, now))) return;
	const parent = run.parentNode!;
	const props = first(run, 'rPr');
	let current: { run: XmlElement; format: Omit<CommentDisplayRun, 'text'> } | undefined;
	const into = (format: Omit<CommentDisplayRun, 'text'>): XmlElement => {
		if (current && sameCommentFormat(current.format, format)) return current.run;
		const copy = run.cloneNode(false) as XmlElement;
		if (props) copy.appendChild(props.cloneNode(true));
		if (!sameCommentFormat(format, now)) setFormat(copy, { ...format, text: '' });
		parent.insertBefore(copy, run);
		current = { run: copy, format };
		return copy;
	};
	for (const node of elements(run)) {
		if (node === props) continue;
		const parts = leaves.get(node) ?? [];
		if (named(node, 't') && parts.length > 1)
			for (const part of parts) {
				const piece = node.cloneNode(false) as XmlElement;
				piece.textContent = part.text;
				piece.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
				into(part).appendChild(piece);
			}
		// An object or a mark without text stays with the text before it.
		else into(parts[0] ?? current?.format ?? now).appendChild(node);
	}
	parent.removeChild(run);
}

/** Gives the text of the comment `element` the formatting of `runs`, when it is their text. */
export function patchCommentFormat(
	element: XmlElement,
	formatted: readonly CommentDisplayRun[],
): void {
	const paragraphs = Array.from(element.getElementsByTagNameNS(WORD_NS, 'p')) as XmlElement[];
	if (paragraphs.map(paragraphText).join('\n') !== commentRunsText(formatted)) return;
	const runs = new Map<XmlElement, Leaves>();
	let offset = 0;
	for (const [index, paragraph] of paragraphs.entries()) {
		if (index) offset++;
		for (const node of paragraphTextNodes(paragraph)) {
			const end = offset + runContentText(node)!.length;
			const run = node.parentNode as XmlElement;
			if (named(run, 'r')) {
				const leaves: Leaves = runs.get(run) ?? new Map();
				leaves.set(node, sliceCommentRuns(formatted, offset, end));
				runs.set(run, leaves);
			}
			offset = end;
		}
	}
	for (const [run, leaves] of runs) formatRun(run, leaves);
}
