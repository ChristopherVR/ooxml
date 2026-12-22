import { diffText } from '../text/text-diff';
import { editedTextRuns } from './edit-text-runs';
import { elements, first, makeW, named, WORD_NS, type XmlElement } from './xml';
import { placedCommentParagraphs, splitCommentParagraphs } from './comment-paragraphs';
import { commentTextEditable } from './comments';
import { paragraphText, paragraphTextNodes } from './paragraph-text';
import { runContentText } from './special-characters';
import { createRun } from './write-run';

/** Keep an unchanged special character's original element, including break/tab attributes. */
function replaceTextNode(node: XmlElement, value: string): void {
	const old = runContentText(node)!;
	if (old === value) return;
	if (named(node, 't') && !/[\t\n\u00ad\u2011]/.test(value)) {
		node.textContent = value;
		node.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
		return;
	}
	const parent = node.parentNode!;
	const insert = (text: string, before: ChildNode | null) => {
		if (!text) return;
		const run = createRun(node.ownerDocument!, { text });
		for (const child of Array.from(run.childNodes)) parent.insertBefore(child, before);
	};
	const kept = named(node, 't') || !old ? -1 : value.indexOf(old);
	if (kept >= 0) {
		insert(value.slice(0, kept), node);
		insert(value.slice(kept + old.length), node.nextSibling);
	} else {
		insert(value, node);
		parent.removeChild(node);
	}
}

/** Patch surviving text nodes in place so their run properties, links and surrounding markup stay. */
export function patchParagraphText(paragraph: XmlElement, text: string): void {
	let nodes = paragraphTextNodes(paragraph);
	if (!nodes.length) {
		const run = makeW(paragraph.ownerDocument!, 'r');
		const node = makeW(paragraph.ownerDocument!, 't');
		run.appendChild(node);
		paragraph.appendChild(run);
		nodes = [node];
	}
	const values = editedTextRuns(
		nodes.map((node) => runContentText(node)!),
		text,
		nodes.map((node) => {
			const holder = node.parentNode?.parentNode;
			return holder && named(holder as XmlElement, 'hyperlink') ? holder : undefined;
		}),
	);
	nodes.forEach((node, index) => replaceTextNode(node, values[index]!));
}

/** Existing soft breaks remain inline; newly inserted newlines make comment paragraphs. */
function commentParagraphs(paragraphs: XmlElement[], text: string): string[] {
	const before = paragraphs.map(paragraphText);
	const changes = diffText(before.join('\n'), text);
	const softBreaks = new Set<number>();
	let offset = 0;
	for (const paragraph of before) {
		for (const match of paragraph.matchAll(/\n/g)) {
			const position = offset + match.index;
			let shift = 0;
			let removed = false;
			for (const change of changes) {
				if (position < change.fromStart) break;
				if (position < change.fromEnd) {
					removed = true;
					break;
				}
				shift = change.toEnd - change.fromEnd;
			}
			if (!removed) softBreaks.add(position + shift);
		}
		offset += paragraph.length + 1;
	}
	const lines: string[] = [];
	let start = 0;
	for (const match of text.matchAll(/\n/g)) {
		if (softBreaks.has(match.index)) continue;
		lines.push(text.slice(start, match.index));
		start = match.index + 1;
	}
	lines.push(text.slice(start));
	return lines;
}

/** A paragraph split or join can change the owner of every subsequent
 * run. Diff the whole comment with a slot for each paragraph boundary,
 * then distribute the surviving leaves, including tabs and inline breaks. */
function reflowComment(element: XmlElement, paragraphs: XmlElement[], lines: string[]): void {
	const doc = element.ownerDocument!;
	const slots: {
		paragraph: XmlElement;
		link?: XmlElement;
		run?: XmlElement;
		node?: XmlElement;
		value: string;
	}[] = [];
	for (const [i, paragraph] of paragraphs.entries()) {
		if (i) slots.push({ paragraph, value: '\n' });
		const add = (run: XmlElement, link?: XmlElement): void => {
			const place = { paragraph, ...(link && { link }) };
			if (named(run, 'pPr')) return;
			if (!link && named(run, 'hyperlink')) {
				for (const child of elements(run)) add(child, run);
				return;
			}
			if (!named(run, 'r')) {
				slots.push({ ...place, node: run, value: '' });
				return;
			}
			for (const node of elements(run)) {
				if (!named(node, 'rPr'))
					slots.push({ ...place, run, node, value: runContentText(node) ?? '' });
			}
		};
		for (const child of elements(paragraph)) add(child);
	}
	if (!slots.length) slots.push({ paragraph: paragraphs[0]!, value: '' });
	const values = editedTextRuns(
		slots.map(({ value }) => value),
		lines.join('\n'),
		slots.map(({ link }) => link),
	);
	const used = new Set<XmlElement>();
	const output: XmlElement[] = [];
	let line = 0;
	let offset = 0;
	let last: { source: XmlElement; target: XmlElement } | undefined;
	function target(source: XmlElement) {
		if (output[line]) return output[line]!;
		const next = used.has(source) ? makeW(doc, 'p') : (source.cloneNode(false) as XmlElement);
		used.add(source);
		const props = first(source, 'pPr');
		if (props) next.appendChild(props.cloneNode(true));
		output.push(next);
		last = undefined;
		return next;
	}
	let lastLink: { source: XmlElement; parent: XmlElement; target: XmlElement } | undefined;
	/** Where text goes in `parent`: in its link again, one for each paragraph it is in. */
	function holder(parent: XmlElement, link: XmlElement | undefined): XmlElement {
		if (!link) return parent;
		if (lastLink?.source !== link || lastLink.parent !== parent) {
			const copy = link.cloneNode(false) as XmlElement;
			parent.appendChild(copy);
			lastLink = { source: link, parent, target: copy };
		}
		return lastLink.target;
	}
	for (const [i, { paragraph, link, run, node }] of slots.entries()) {
		const text = values[i]!;
		let at = 0;
		const original = node && runContentText(node);
		if (node && original === undefined) {
			const parent = holder(target(paragraph), link);
			last = undefined;
			if (run) {
				const copy = run.cloneNode(false) as XmlElement;
				const props = first(run, 'rPr');
				if (props) copy.appendChild(props.cloneNode(true));
				copy.appendChild(node.cloneNode(true));
				parent.appendChild(copy);
			} else parent.appendChild(node.cloneNode(true));
		}
		while (at < text.length) {
			const parent = target(paragraph);
			const room = lines[line]!.length - offset;
			if (!room) {
				if (text[at++] !== '\n') throw new Error('Invalid comment paragraph boundary.');
				line++;
				offset = 0;
				last = undefined;
				continue;
			}
			const piece = text.slice(at, at + room);
			if (run && node && original !== undefined) {
				if (last?.source !== run) {
					const copy = run.cloneNode(false) as XmlElement;
					const props = first(run, 'rPr');
					if (props) copy.appendChild(props.cloneNode(true));
					holder(parent, link).appendChild(copy);
					last = { source: run, target: copy };
				}
				const leaf = node.cloneNode(true) as XmlElement;
				last.target.appendChild(leaf);
				replaceTextNode(leaf, piece);
			} else {
				parent.appendChild(createRun(doc, { text: piece }));
				last = undefined;
			}
			at += piece.length;
			offset += piece.length;
		}
	}
	target(paragraphs.at(-1)!);
	if (output.length !== lines.length || output.some((p, i) => paragraphText(p) !== lines[i]))
		throw new Error('The comment edit could not preserve its paragraph text.');
	for (const paragraph of paragraphs) element.removeChild(paragraph);
	for (const paragraph of output) element.appendChild(paragraph);
}

/** Puts an empty run at both sides of each link, for text typed there; returns those added. */
function addLinkEdges(element: XmlElement): XmlElement[] {
	const doc = element.ownerDocument!;
	const isPlain = (node: ChildNode | null) =>
		node?.nodeType === 1 && named(node as XmlElement, 'r');
	return Array.from(element.getElementsByTagNameNS(WORD_NS, 'hyperlink')).flatMap((link) => {
		const parent = link.parentNode;
		if (!parent || !named(parent as XmlElement, 'p')) return [];
		return [link, link.nextSibling].flatMap((before) => {
			if (isPlain(before === link ? link.previousSibling : before)) return [];
			const run = makeW(doc, 'r');
			run.appendChild(makeW(doc, 't'));
			parent.insertBefore(run, before);
			return [run];
		});
	});
}

/** A link whose text was deleted goes with it. */
function removeEmptyLinks(element: XmlElement): void {
	for (const link of Array.from(element.getElementsByTagNameNS(WORD_NS, 'hyperlink')))
		if (
			!paragraphText(link) &&
			elements(link).every((run) =>
				elements(run).every((node) => named(node, 'rPr') || runContentText(node) !== undefined),
			)
		)
			link.parentNode?.removeChild(link);
}

/** `fixed` are the paragraph lengths of a comment with pictures or tables, whose paragraphs stay. */
export function patchCommentText(
	element: XmlElement,
	text: string,
	fixed?: readonly number[],
): void {
	const edges = addLinkEdges(element);
	replaceCommentText(element, text, fixed);
	for (const run of edges) if (!paragraphText(run)) run.parentNode?.removeChild(run);
	removeEmptyLinks(element);
}

function replaceCommentText(element: XmlElement, text: string, fixed?: readonly number[]): void {
	const doc = element.ownerDocument!;
	const paragraphs = Array.from(element.getElementsByTagNameNS(WORD_NS, 'p')) as XmlElement[];
	const kept = fixed && splitCommentParagraphs(text, fixed);
	if (kept?.length === paragraphs.length) {
		for (const [index, paragraph] of paragraphs.entries())
			if (paragraphText(paragraph) !== kept[index]) patchParagraphText(paragraph, kept[index]!);
		return;
	}
	// A co-author's record can lack the place of each paragraph. All of them stay, as one can hold
	// only a picture, and all of the text is written.
	if (paragraphs.length && !commentTextEditable(element)) {
		const placed = placedCommentParagraphs(paragraphs.map(paragraphText), text);
		for (const [index, paragraph] of paragraphs.entries())
			if (paragraphText(paragraph) !== placed[index]) patchParagraphText(paragraph, placed[index]!);
		return;
	}
	const lines = commentParagraphs(paragraphs, text);
	if (paragraphs.length && lines.length !== paragraphs.length)
		return reflowComment(element, paragraphs, lines);
	for (let index = 0; index < Math.max(lines.length, paragraphs.length); index++) {
		let paragraph = paragraphs[index];
		if (!paragraph) {
			paragraph = makeW(doc, 'p');
			const properties = first(paragraphs.at(-1), 'pPr');
			if (properties) paragraph.appendChild(properties.cloneNode(true));
			element.appendChild(paragraph);
		}
		if (index >= lines.length && paragraph.parentNode === element) element.removeChild(paragraph);
		else patchParagraphText(paragraph, lines[index] ?? '');
	}
}
